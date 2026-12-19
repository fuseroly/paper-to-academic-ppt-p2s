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
  master footer bar.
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
* A figure with no PNG (crop failed, text input, `--no-captions`) is never
  faked: the slide keeps the caption and records a `figure_unavailable`
  uncertainty; `figures_embedded` then flags the expectation.

## Speaker notes

* Notes are written to real `notesSlide` parts linked from
  `notesMasterIdLst`; the notes master gets **its own copy of the theme**
  (`ppt/theme/themeN.xml`) so PowerPoint opens the package without repair.
* Notes text layout: `SAY: ...`, `TRANSITION: ...`, `IF ASKED: ...` (0..n),
  `SOURCE: <refs> | p. <pages>`, optional `TIMING:`.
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
text (the footer) is whitelisted so a template that places its own footer a
point or two off the edge does not fail the run.
