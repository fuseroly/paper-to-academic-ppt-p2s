# Template, layout and build rules

The builder (`p2s_build.py` + `p2s_pptx.py`) edits the template in place as an
OOXML package: masters, layouts, theme, slide size and any non-placeholder
design shapes stay byte-identical; slides are written on the template's own
layouts.

## Template discovery and preservation

* Template = `.pptx` / `.potx` from `case.json` / name hints / zero-slide
  package (see `workflow.md`). If none exists, the embedded default template
  is used: 16:9 (12192000 x 6858000 EMU), theme fonts Calibri Light / Calibri,
  dark slate + blue accent, 7 layouts - Title Slide, Section Header, Title and
  Content, Two Content, Title Only, Picture with Caption, Blank - and a
  master footer bar. Its 9 pt footer line sits in a 138000 EMU tall text box
  centred 1.6 pt above the bar centre, so the glyph box ends 1.6 pt above the
  slide bottom and is vertically centred in the 10.87 pt bar (a regression
  check in `selftest.py` fails if the line would cross the slide edge).
* Template sample slides are removed before building; masters, layouts, theme
  parts and `presentation.xml` slide size are kept.
* `build_report["template_preserved"]` records layouts before/after, masters
  before/after, slide size before/after and theme fonts; validation check
  `template_preserved` fails if any of them changed.
* If the template has zero usable layouts the embedded default template is
  used and a build warning is recorded.

## Layout choice (`choose_layout`)

Each layout is classified from its placeholder types (`title`/`ctrTitle`,
`body`/`obj`/`subTitle`, `pic`, `tbl`, `dt`, `ftr`, `sldNum` ...) and scored
against the slide's role and content:

| slide content | preferred mode | layout properties used |
|---|---|---|
| role `title` | `title` | title + subtitle placeholder (ctrTitle + subTitle) |
| figure/table with bullets | `two_col` | two content/body placeholders: bullets in the left one, the picture replaces the right one |
| figure/table with bullets, no two-content layout | `single` | one body placeholder: bullets box shrunk to 42 % width (left), picture placed at 55 % width (right), caption textbox below |
| figure/table without bullets, layout has a picture placeholder + body/caption | `pic_caption` | picture into the picture placeholder, caption into the remaining body placeholder (or a textbox) |
| bullets only | `single` | one content placeholder; if the template has no bullets in that level's style an explicit `buChar` is added |
| role `section` / closing / no body placeholder | `section` or textbox | Section Header layout if present, else Title Only / Blank with a textbox in the content area |

Layout order from the template is used as a tie-breaker so the first matching
layout wins.

## Placeholder handling

* Placeholder geometry is resolved from the slide -> layout -> master
  inheritance chain; new slides on a layout get the layout's placeholder
  classes and explicit geometry.
* Literal text placeholders are filled; decorative placeholders (`dt`, `ftr`,
  `sldNum`) are left alone.
* Placeholders that end up unused are removed from the slide, so no
  "Click to add text" prompt remains (`no_empty_placeholders` and
  `no_placeholder_prompts` checks; removed ids are in
  `build_report["slides"][i]["removed_placeholders"]`).
* Starting-deck slides keep their existing non-placeholder shapes (badges,
  rules, pictures) untouched; only placeholders are rewritten.

## Text formatting and fitting

* Title text comes from the title placeholder; if it would wrap beyond its
  box the font size is shrunk in 5 % steps down to 12 pt (recorded as
  `shrunk: true`, `font_pt` in the build report).
* Bullets honour `level` (0 / 1), `**bold**` inline markup and the template's
  own bullet / indent style; `bullet: false` paragraphs (captions, credits)
  get `buNone`.
* Height estimation: wide characters (CJK) count as 1 em, Latin characters
  about 0.52 em; line height 1.21 x font size plus 0.30 x font size paragraph
  spacing; compared against the placeholder box minus insets. Overflow is
  flagged by the `no_text_overflow_estimate` check rather than hidden.
* Captions: bold `Fig. N.` / `Table N.` label, 10 pt gray caption text, and a
  8.5 pt `Source: <credit>` line; no bullet glyph.
* Language tags (`lang`) are written on runs for correct proofing.

## Pictures

* Cropped figure/table PNGs are embedded into `ppt/media/imageN.png` with a
  proper relationship; aspect ratio is preserved ("contain" fit inside the
  target box) and the effective geometry of picture placeholders is updated.
* A table slide with valid `table_data` (see below) uses a native table
  instead of the picture when it fits; the PNG stays in the spec as fallback.
* A figure with no PNG and no usable native table (crop failed, text input,
  `--no-captions`) is never faked: the slide keeps the caption and records a
  `figure_unavailable` uncertainty; `figures_embedded` then flags the
  expectation.

## Native tables (`table_data`)

* A `table` slide whose `table_data` passes `p2s_spec.valid_table_data`
  (2-8 columns, 1-16 data rows, cells <= 80 chars, >= 60% filled, rectangular,
  filled header) gets a real PowerPoint table: an `a:graphicFrame` holding
  `a:tbl` (text is editable and readable by python-pptx / PowerPoint /
  LibreOffice), written by `Pptx.add_table`.
* Fitting (`p2s_build.plan_table` / `_table_metrics`): fonts are tried from
  16 pt down to 9 pt (`TABLE_FONT_STEPS`). Column widths start proportional to
  the text they hold but are never narrower than the column's widest word at
  that font size, so no renderer breaks a word inside a cell; row heights are
  `lines * font * 1.22 + 7 pt` for the wrapped text. The largest size at
  which the table's width and height fit the picture box is used
  (`table_placement = {mode: native_table, rows, cols, font_pt, fits: true}`).
* If no size in 16..9 pt fits (too many columns, long cells), the cropped PNG
  is placed instead (`table_placement.mode = picture`). If there is no PNG
  either, the table is written at 9 pt as a best effort (`fits: false`) and
  the overflow estimate / rendered-PDF geometry checks report it.
* Styling: direct formatting only, no theme dependency - header row in theme
  `accent1` with bold white centred text, banded body rows (`F3F6FA` on even
  rows), thin `BFC9D4` borders, vertically centred cells; `firstRow` /
  `bandRow` flags and the built-in GUID `{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}`
  are written for PowerPoint's table tools. CJK cells get the same `<a:ea>`
  typeface and `lang` as every other CJK run.
* The table replaces the picture in the same box; the caption and
  `Source: <credit>` line are placed below as for figures.
* Validation: `deck_outline` reports `n_tables` and the table text in
  `texts`; `figures_embedded` accepts a native table in place of a picture;
  numbers in the cells are checked against the paper text like any other
  number on the slide.

## Speaker notes

* Notes are written to real `notesSlide` parts linked from
  `notesMasterIdLst`; the notes master gets **its own copy of the theme**
  (`ppt/theme/themeN.xml`) so PowerPoint opens the package without repair.
* Notes text layout: `SAY: ...`, `TRANSITION: ...`, `IF ASKED: ...` (0..n),
  `SOURCE: <refs> | p. <pages>`, optional `TIMING:`.
* Note content is generated from the slide's own data (`p2s_spec._notes_for`,
  en / zh): `SAY` = claim + key number+unit expressions + caption caveat
  (schematic figures: "not experimental data"); `IF ASKED` = what the
  figure/table shows, how solid the comparison is (from the caption's
  statistics), method and limitation prompts. The agent content pass may
  rewrite them; `validate_spec` warns when `say` repeats the title or a
  bullet verbatim.
* Validation checks that every slide has notes (>= 15 chars) and that the
  notes are not a verbatim copy of the slide text
  (`notes_not_slide_copy`).

## Starting-deck adaptation

* If a starting deck exists, its slides are reused in order: slide `i` of the
  spec rewrites base slide `i` (the base layout is kept when it still fits the
  role, otherwise the best template layout is used), and the title / body /
  subtitle placeholders are refilled; leftover placeholders are removed.
* Extra trailing base slides are deleted (sldId + relationships + notes parts
  + content-type overrides). If the spec needs more slides, new slides are
  added from the template layouts. `build_report.slides[i].action` is
  `adapted` or `added`.
* Validation check `starting_deck_adapted` fails if a starting deck was
  present but none of its slides was adapted.

## Deterministic package output

* Zip entries are written in a stable order (`[Content_Types].xml` first) with
  a fixed timestamp (2020-01-01 00:00:00), so rebuilding the same spec gives
  byte-identical `deck.pptx` (covered by `selftest.py`).
* XML is serialised with the original root namespace declarations so
  `mc:Ignorable` prefixes stay valid.

## Fonts

Theme fonts of the template are kept. `fonts_available` compares the theme
major/minor fonts against installed fonts (`fc-list` on Linux/macOS, the
Windows Fonts directory on Windows). A missing font is reported, not silently
replaced.

CJK runs get an explicit East-Asian typeface: the template theme's EA font
(`<a:majorFont>/<a:minorFont>/<a:ea>` or the `Hans` script font) when installed,
otherwise the first installed font among `Microsoft YaHei`, `SimSun`,
`Noto Sans CJK SC`, `Source Han Sans SC`, `WenQuanYi Zen Hei`, `PingFang SC`,
`DengXian`; if none is found the theme font is kept and `build_report.warnings`
says so. They also carry `lang="zh-CN"` (`altLang="en-US"` when the run mixes
Latin characters). Runs that came with a starting deck are fixed up the same
way (`ensure_ea_fonts`), and `ea_font_present` verifies every CJK run.

## Keep-out zones and rendered-PDF geometry

Non-placeholder shapes on the slide master (and on the layout when
`showMasterSp` is on) are decorative keep-out zones for slide text - footer
bars, logos, rules. Shapes covering 60% or more of the slide (backgrounds) are
ignored. `Pptx.decorative_keepouts()` returns their rectangles in points per
layout plus the texts the master/layout draws itself. After rendering,
`p2s_pdfqa.audit_pdf` checks the PDF against these zones and for text overlap,
page-edge overflow, blank pages, missing glyphs and tiny fonts; template-owned
text (the footer) is whitelisted so a supplied template that places its own
footer a point or two off the edge is reported (`template_overflows` /
`template_lines_whitelisted` in `geometry.counts`, detail of
`render_no_boundary_overflow`) but does not fail the run. The skill never
edits a supplied template's master/layout shapes to "fix" such text: the
template stays byte-identical. Only the embedded default template (used when
no template is supplied) is authored to keep its footer line inside the slide.
