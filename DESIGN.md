# deckkit — design (fixed interface for all builders)

Goal: cut the token cost of Claude-assisted PowerPoint work. Today every deck round writes a
one-off script (r7_label.py, r8_layout.py, r11_push.py, w40_*.py ...) and Claude re-reads OOXML and
re-derives the render pipeline. deckkit turns the recurring operations into one CLI, so Claude
reads a compact Markdown extract, writes a small YAML spec, and only looks at images of slides a
deterministic lint (or a cheap Haiku pass) flagged.

Cross-platform: macOS and Windows. Everything is pure Python except the PowerPoint render
backend, which has a mac path (osascript) and a Windows path (PowerShell COM).

```
pptx --extract--> deck.md + deck.json
spec.yaml --apply--> out.pptx --render--> pdf + png/ + sheet.png
out.pptx (+pdf) --lint--> findings.json (+ list of flagged pngs)
out.pptx --diff base.pptx--> per-slide text diff + changed zip members
out.pptx --push target--> md5-guarded, backed-up copy onto the shared (OneDrive/Teams) file
```

## Layout

```
deckkit/
  pyproject.toml            console script: deck = deckkit.cli:main      (core)
  deckkit/__init__.py                                                     (core)
  deckkit/cli.py            argparse dispatcher                           (core)
  deckkit/util.py           shared helpers — written by main, read-only for everyone
  deckkit/extract.py        (core)
  deckkit/apply.py          (core)  ops: see § apply
  deckkit/merge.py          (core)  import slides from another pptx (used by apply op `import`)
  deckkit/lint.py           (lint)
  deckkit/render.py         (foreman)  + deckkit/scripts/ppt_export_mac.sh, ppt_export_win.ps1
  deckkit/animate.py        (foreman)  used by apply op `animate` and by `deck animate`
  deckkit/push.py           (foreman)
  deckkit/diff.py           (foreman)
  tests/test_<module>.py    each owner writes its own; fixtures built inside tests with python-pptx
                            under tmp_path (no binary fixtures in git)
skill/SKILL.md              (main) the Claude workflow; installed to ~/.claude/skills/deck/
```

## Module contract

Every command module exposes `main(argv: list[str]) -> int` with its own argparse.
`cli.py` maps `deck <cmd> ...` to `importlib.import_module(f"deckkit.{cmd}").main(rest)` for
cmd in {extract, apply, lint, render, animate, push, diff, check, md5}. `md5` is implemented in cli.py.
Modules may import only `deckkit.util` plus their own module, EXCEPT: apply.py may import
`deckkit.merge` and `deckkit.animate.apply_plan(prs_path_in, plan: dict, path_out)`.
Exit codes: 0 ok, 1 findings/errors (lint, check, push guard, refused save), 2 usage or
unusable input file (see "Input safety"). `python -m deckkit` == `deck`.
Never modify the input file in place; outputs go to -o. Stdout = machine-readable result
(paths, JSON with --json); human chatter to stderr.

## Shared helpers (deckkit/util.py)

`EMU_PER_IN, EMU_PER_PT, NS, IS_MAC, IS_WIN, emu_to_in, md5, load, parse_slide_list("3,5-7", n),
slide_title, resolve_slide(prs, 3 | {"title": "Battery"}), resolve_shape(slide, 12 | "title" |
"Shape name"), safe_copy, DeckError, open_zip, check_zip_limits`. Slide numbers are 1-based
everywhere.

## Input safety (deckkit/util.py, one place)

Every command that parses a deck calls `util.load(path)` (apply's import source too), which first
runs `util.open_zip`: file exists -> first 8 bytes are not the CFB signature `D0CF11E0A1B11AE1`
(encrypted .pptx or legacy .ppt: "encrypted or legacy .ppt ...") -> opens as zip -> limits from the
central directory, before anything is read: > 10 000 members, any member > 256 MiB, total
uncompressed > 512 MiB, or a member > 10 MiB compressing more than 200:1. The same limits are then
enforced on the sizes the members really inflate to (each member is stream-inflated 1 MiB at a
time from its raw bytes, nothing kept), so a zip whose central directory/local header lie about
the size is refused with flat memory; a member whose real size differs from the declared one is a
corrupt zip, and compression methods other than stored/deflate are refused. All of these, a missing
file, and a bad/truncated zip are `DeckError(msg, 2)`; a package python-pptx cannot read
(missing part, XML syntax error, entity amplification) is `DeckError(msg, 1)`.
`DeckError` subclasses SystemExit (`.code` = exit code, `.message`); `deckkit.cli.main` prints
`deck <cmd>: <message>` and returns the code. An unexpected exception prints one line plus
`set DECKKIT_DEBUG=1 for the traceback` (exit 1); with `DECKKIT_DEBUG=1` it propagates.
`push` onto a target it cannot open for writing exits 1 before any backup is made; a copy that
fails halfway exits 1 and keeps the backup.

## extract

`deck extract IN.pptx [-o deck.md] [--json deck.json] [--slides 3,5-7] [--no-notes]`
Compact, token-cheap Markdown. One block per slide:

```
## S3 · layout "Title and Content" · 13.33x7.5in
title: Battery bank sizing
#2 "Title 1" (0.5,0.3 12.3x1.0) 32pt: Battery bank sizing
#5 "TextBox 4" (0.6,1.5 6.0x4.8) 18pt:
  - LFP 48 V, 100 Ah
  - VRLA 2x 12 V
#7 "Picture 6" picture (7.0,1.5 5.8x4.3) media/image3.png
#9 "Table 8" table 3x4:
  | a | b | c |
  ...
#11 "Chart 1" chart (bar)
anim: [load] in #7 · [click 1] in #9, out #7  (static render overlays all steps)
notes: Speaker text...
```
Geometry in inches, 2 decimals; font size = the dominant run size (or `?`). Groups are
listed with children indented. Empty text shapes are listed with `(empty)`. The JSON form holds
the same data (`slides[].shapes[] {id,name,kind,x,y,w,h,font_pt,text,paragraphs[],children}`).
`anim:` (only on animated slides) lists the build order from `p:timing`: step `[load]` runs with
the slide, each `clickEffect` starts `[click N]`; per step the shape ids grouped by
`in`/`out`/`emph`/`path` (presetClass). JSON: `slides[].anim[][] {class, shape_id}`. A static
render shows every step at once, so overlap on such a slide may be intended.

## apply

`deck apply IN.pptx SPEC.yaml -o OUT.pptx [--dry-run]`
SPEC: `ops:` list, applied in order; on any error nothing is written. `--dry-run` prints what
each op would change (one line per op). Slide refs: int or `{title: substr}`; resolved against
the deck *as it is at that op*. Shape refs: id, `title`, or name.

| op | fields | notes |
|---|---|---|
| set_text | slide, shape, text OR paragraphs: [str or {text, level, bold}] | keep first run's formatting per paragraph |
| replace | find, replace, slides? (list/"3,5-7"), regex?, expect? | across runs inside one paragraph; `expect: n` (whole number >= 0) = the needle must match exactly n times on the targeted slides as of this op, else the whole apply fails and writes nothing |
| notes | slide, text | create notes slide if missing |
| order | keep: [old slide numbers in new order] | drops slides not listed (see "Removing slides") |
| duplicate | slide, after? | deep-copies shapes + rels (pictures) |
| delete | slides | see "Removing slides" |
| move | slide, shape, x?, y?, w?, h? (inches) | |
| remove_shape | slide, shape (ref or list of refs) | drops unreferenced picture/media rels; refuses an animated shape |
| font | slide?, shape?, size?, color? (hex), bold?, name? | all runs in scope |
| image | slide, shape (existing picture → replace blob, keep frame) OR box: [x,y,w] (add; height from aspect) , path | |
| pagenums | rule: auto OR {left_in, tol_in}, start?: 1, skip?: [slides] | auto = one digit-only box per slide at a common x |
| import | from: other.pptx, slides: "3,5", at: N | merge.py; copies pictures/media rels; maps to the destination layout with the same name, else the first layout |
| animate | plan: path.yaml OR inline plan | animate.apply_plan |

## check

`deck check IN.pptx [--json] [--xsd] [--baseline BASE.pptx]` — package validator, `deckkit/check.py`.
Exit 0 clean, 1 findings, 2 unusable input. Plain output: `code: part: msg` lines; `--json`: a list
of `{code, part, msg}` (xsd findings also carry `line`). Never modifies the file.

Structural checks (always): `dup-member` (zip member name twice), `rel-target-missing`,
`content-type-missing` (no Default/Override for a member; `[trash]/` ignored),
`override-missing-part`, `rid-duplicate`, `rid-dangling` (an `r:*` attribute whose id is not in the
part's rels; empty `r:id=""` is ignored), `shape-id-duplicate` (per slide, mc:Fallback copies
ignored), `sldid-duplicate`, `sldmasterid-duplicate`, `sldid-range` (< 256), `notes-backref`
(slide <-> notesSlide; a slide rel of a notes page that its XML uses via `r:id` is a hyperlink,
which PowerPoint writes too, not a back-reference), `section-sldid-missing` (p14:sectionLst), `layout-rel` (slide without
exactly one slideLayout rel), and the PowerPoint-repair denylist `empty-txbody` (no a:p),
`color-invalid` (srgbClr not 6 hex), `number-invalid` (NaN/inf in a numeric attribute: x, cx, sz, val, ...; names, alt text and other
free text never trigger it), `tablestyle-duplicate`,
`prst-invalid` (not an ST_ShapeType value). `--xsd` adds code `xsd`: slide, layout and master XML
validated against the ECMA-376 5th ed. Transitional schemas vendored in `deckkit/schemas/` (source
and licence note in its README). Before validating, `mc:AlternateContent` is resolved (Fallback,
else Choice) and elements/attributes in namespaces outside the vendored set (p14, p15, a14, ...)
are dropped. A short override list in check.py (`XSD_VALUE_OVERRIDES`) rewrites values PowerPoint
writes in a form the schema's type does not admit (`a:buSzPct/@val="100000"`, integer 1/1000 percent,
vs the `N%` pattern of ST_TextBulletSizePercent) before validating, keeping the range check; the
XSD files stay unedited. `--baseline BASE.pptx` reports only findings whose (code, msg) BASE does
not have. A part with a DOCTYPE or an entity reference is `xml-syntax` (a save drops the DOCTYPE and
leaves `&x;` undefined); the same applies to a part that is not well-formed.

Library (also for render, slice B): `check.check_package(zip_or_path_or_bytes, xsd=False) ->
list[{code, part, msg}]`, `check.new_findings(findings, baseline)`, `check.guard(out_path,
src_path=None)` which raises `DeckError` (exit 1). Every writer (apply, apply `import`/`animate`,
`deck animate`) calls `guard` on the temp file before renaming it onto `-o`: any finding the
input deck did not already have refuses the save (no `-o`, no temp file); `dup-member` and
`rel-target-missing` refuse even when the input had them. The pre-save check never runs the XSD.
`check.refuse_duplicate_members(names)` is the same refusal for `animate`, which copies zip members
and runs before the first write (zipfile would otherwise warn "Duplicate name" on stderr). apply
also refuses, with a one-line message, when the saved package cannot be reopened. YAML specs and
plans are read with `util.load_yaml` (one-line `invalid YAML (line, column)` error, exit 1); an
unwritable `-o` of `animate` is a one-line error, exit 1.

## Removing slides, sections (delete, order, duplicate, add_slide, import)

`merge.remove_slides(prs, sldId elements)` removes a slide together with every reference to it:
hyperlink/action elements (`a:hlinkClick`, `a:hlinkHover`, ... e.g. `ppaction://hlinksldjump`) that
point at it from any remaining part reachable from the presentation (slides, layouts, masters,
notes pages, charts, SmartArt data) are removed and their rel dropped, the shape stays, and stderr gets `warning: S<n> #<shape id>: link to a removed slide dropped (shape kept)` (`S<n> notes #<id>` for
a notes page, the part name for other parts)
per link (n = the slide's number before the op; also printed by `--dry-run`); its entries in
`p:custShowLst` go (a show left empty is deleted with its `p:showPr` reference); its
presentation rel goes. Without this the slide stayed reachable through the link rel and its part
name collided with the renumbered ones (duplicate zip members).
`merge.sync_sections(prs)` (after every op that adds, removes or moves slides) keeps
`p14:sectionLst` consistent: ids that no longer exist or are listed twice are removed, an unlisted
slide joins the section of the slide before it (the first slide: the first section), each
section's ids follow the slide order. `order` can leave a section non-contiguous; it is not
split. Image replace also removes an `asvg:svgBlip` twin (and its rel) of the replaced picture.

## lint

`deck lint IN.pptx [--pdf rendered.pdf] [--png-dir DIR] [--min-font 12] [--json] [--slides ...]`
Deterministic, no model. Each finding: `{slide, shape_id, rule, severity: error|warn|info, msg}`; `info` never changes the exit code and never flags a slide.
Rules (as implemented; one function per rule in lint.py, group children use chOff/chExt):

| rule | severity | fires when / exemptions |
|---|---|---|
| off-slide | error (text shape partly off), warn (non-text partly off, e.g. picture bleed; or entirely off-canvas) | box beyond the slide by > 0.02 in; rotated and grouped shapes skipped. A picture whose frame bleeds but whose visible pixels do not is skipped: the non-transparent bounding box of an image with an alpha channel (alpha > 8, after `srcRect` crop, mirrored for `flipH`/`flipV`) lies on the slide. Chosen because it is exact, cheap (one image decode, only for bleeding pictures) and needs no tolerance to tune; an opaque image cannot show an empty margin, so it still fires |
| overlap | warn; error only when the PDF shows the text colliding | two text-bearing boxes intersect > `overlap_min_frac` (0.10) of the smaller. Skipped: backgrounds (>= 90% of the slide), same group, rotated, intersection depth < 0.1 in (edge strip), a box centred in the other, a small box >= 85% inside a bigger text box but clear of its estimated text (alignment/anchor aware). With a PDF that shows no collision the pair is dropped |
| small-font | warn | explicit run size x normAutofit fontScale < `min_font` (12); with a PDF also rendered span sizes. Page-number boxes and ftr/dt/sldNum/hdr placeholders skipped |
| overflow-est | warn | autofit off and not an inherited-autofit placeholder; per-run width estimate (a run, paragraph or shape list style without a size inherits it along slide -> layout placeholder -> master placeholder -> master `txStyles` (`titleStyle` / `bodyStyle` / `otherStyle` by placeholder type) -> the presentation's `defaultTextStyle` for the paragraph's level, else 18 pt), line pitch 1.1 em; fires when needed height > box + max(0.15 in, 15%). Width per character: the real glyph advance (fontTools, bold/italic face when present, all-caps uppercased) when the run's typeface is installed: explicit `a:latin` (`a:ea` for CJK characters), `+mj-*`/`+mn-*` theme references and runs with no font at all resolve to the slide's theme (heading font in title placeholders, body font elsewhere; fonts the master text styles override are not seen). The font file is found by family name in `/System/Library/Fonts{,/Supplemental}`, `/Library/Fonts`, `~/Library/Fonts`, the bundled `Contents/Resources/DFonts` of PowerPoint.app and the other installed Microsoft Office apps, Office's per-user cloud fonts `~/Library/Group Containers/UBF8T346G9.Office/FontCache/*/CloudFonts`, `%WINDIR%\Fonts` (also `%LOCALAPPDATA%\Microsoft\Windows\Fonts`, `/usr/share/fonts`, `~/.fonts`; exact file-name guess first, then a name-table scan by legacy (nameID 1) and typographic (nameID 16) family in every language, so 微软雅黑 / 等线 / 游ゴシック resolve like Microsoft YaHei / DengXian / Yu Gothic; each real folder and file is read once, cached per process); among several faces the `OS/2` weight nearest 400 (regular) / 700 (bold) wins and a missing italic falls back to upright. Otherwise (font not installed, glyph missing, empty theme `ea`) the flat estimate: 0.5 em, 1.0 em CJK/full-width, 0.62 em all-caps. No kerning. Skipped on any slide the PDF covers |
| empty-placeholder | warn | empty content placeholder (not ftr/dt/sldNum/hdr): PowerPoint shows its prompt text in edit view |
| no-title | warn | no filled title/ctrTitle placeholder and no text box with top < 20% and bottom <= 30% of the slide height whose largest explicit run is >= 20 pt. Exempt: sparse cover and closing slide (first/last slide of a deck with >= 2 slides, no table or chart) that has a text box of <= 80 characters whose largest explicit run is >= the deck's title size (median largest run of the title placeholders / top-band text boxes found on the deck's slides; 24 pt if none), and at most 4 other text boxes (page numbers and ftr/dt/sldNum/hdr not counted) none longer than 60 characters, so a closing content slide (big number plus a sentence) is still flagged. The closing slide may also be followed by backup slides: the sparse slide just before the first slide headed Backup / Appendix / Annex / Anhang / 附录 / 付録 (a text box of <= 40 characters starting with the word; never slide 1), or any sparse slide whose text starts with a closing phrase (Thank you, Questions, Q&A, Danke, Merci, 谢谢, ありがとう, ...), is exempt wherever it sits |
| stretched-image | warn | picture frame aspect differs from the visible image aspect (pixel size after `srcRect` crop) by > 5% (decision D12). The frame's own w:h is always the drawn aspect: rotation turns the picture as a whole and never changes it, so rotated pictures are checked like any other. A picture with an `svgBlip` is measured by its SVG (`viewBox`, else `width`/`height` in absolute units); the PNG next to it is only a fallback. Skipped: SVG without a usable size, linked/unreadable images, tiled fills, `fillRect` insets |
| no-alt-text | info | picture or chart without `descr` (or blank), unless marked decorative (`a16:decorative`) |
| low-contrast | warn | text run with an explicit sRGB colour on an explicit sRGB solid colour (the shape's fill, else the slide background when the shape has no fill and no picture/chart/filled shape lies >= 25% under it, counting earlier shapes on the slide and the layout's and master's non-placeholder shapes; master shapes only while the slide and layout show them, `showMasterSp`), WCAG contrast ratio < 3:1. Theme colours, transforms, alpha, gradients and pictures are unknown and skipped |
| pagenum-seq | error | page-number candidates (digit-only, common x) not a consistent sequence (any constant offset, skipped unnumbered slides allowed) |
| font-mix | warn | > 3 font families on one slide, ignoring Symbol/Wingdings/Webdings and theme refs |

With `--pdf`: `overflow-pdf` (error; warn for a spAutoFit box saved with a stale size) — PyMuPDF
glyph spans of each page are mapped to shapes by text and geometry; a span lying outside its
owner's box (+ 0.05 in) or off the page fires. Layout/master shapes count as allowed regions.
PDF pages must match all, visible or selected slides, else the PDF checks are skipped (stderr
note). This is the ground truth.
With `--png-dir`: print the flagged slides' PNG paths (one per line, after the findings), so an
agent only opens those images. A slide is flagged if it has an error, or a warn from a rule other
than `small-font` (small-font alone is too common to justify an image; `info` findings never flag). With `--json --png-dir`
stdout is a single object `{"findings": [...], "flagged_pngs": [...]}` (valid JSON); `--json`
alone still prints the bare findings list. In `overflow-pdf`, a span
inside a picture/chart frame is never blamed on a text shape, and a span outside every box is
blamed only on a shape whose copies of that text are not already rendered inside its own box.
Exit 1 if any error.

## render

`deck render IN.pptx -o OUTDIR [--engine auto|powerpoint|soffice] [--slides ...] [--dpi 110]
[--sheet] [--crop "S:x0,y0,x1,y1"]`
Writes OUTDIR/<stem>.pdf, OUTDIR/png/<stem>-NN.png, and with --sheet OUTDIR/sheet.png (a
contact sheet: up to 12 thumbnails per image, 4 columns, slide number stamped in a corner;
sheet-2.png ... for more) — one image gives an overview of the whole deck.
`--slides` renders only those (build a copy keeping only those slides via sldIdLst, as in
the existing pipeline). `--crop` writes a zoomed crop (inches) of slide S at 2x dpi.
Engines:
- powerpoint on mac: port of `ppt_export.sh` (name-guarded AppleScript, `POSIX file` coercion,
  ABORT check). Never touch any other open presentation. D14: PowerPoint only ever reads and
  writes inside its own sandbox container; any other folder makes macOS show "Grant File Access",
  which blocks `open` and, if PowerPoint was already running, poisons the user's session (-9074)
  until someone clicks. So render copies the deck into a unique per-run subfolder
  `~/Library/Containers/com.microsoft.Powerpoint/Data/tmp/pptx-export/export_<pid>_<hex>/`,
  PowerPoint exports the PDF next to it there, and render copies the PDF out. The script refuses
  any path outside the container and render checks both paths before starting it. If macOS denies
  the caller access to the container (`Operation not permitted`, seen 2026-10-21 from the Claude
  Code CLI) the export fails (no fallback folder); `--engine auto` then falls back to soffice and
  logs why. `DECKKIT_PPT_DIR` is deckkit's own staging/destination folder (never shown to
  PowerPoint): when set, the deck goes work copy -> `DECKKIT_PPT_DIR` -> container and the PDF
  container -> `DECKKIT_PPT_DIR` -> OUTDIR; unset, the copies go straight between the work copy /
  OUTDIR and the container.
  Lifecycle (H10-H12, user rule D9: deckkit closes what it opened): render.py stages the copy
  (per-run folder, as above) and runs the script in its own process group. Before staging,
  `check.check_package` runs on the file PowerPoint would open: a deck with findings goes to soffice under auto (`engine: soffice (deck fails ...)`) and exits 1 under `--engine
  powerpoint`; it never reaches PowerPoint. The export times out after 60 s (env
  `DECKKIT_PPT_TIMEOUT`, seconds; the script's AppleScript timeout equals it, render kills the
  process group 15 s later). On every path (ok, error, timeout, repair/alert dialog) render
  closes its copy (by name; other presentations are never touched), quits PowerPoint when it was
  not running before the export (SIGTERM/SIGKILL if a dialog stops the quit), and deletes the
  per-run container folder (deck, PDF, `~$` lock file) and the files it staged in
  `DECKKIT_PPT_DIR`; a `DECKKIT_PPT_DIR` that render created is removed again. PowerPoint is only talked to when it already runs (a cleanup never
  launches it). A PowerPoint that was running keeps running. `--engine auto` prints
  `engine: <powerpoint|soffice> (<reason>)` on stderr, again with `soffice` when it falls back.
- powerpoint on Windows: PowerShell COM (`PowerPoint.Application`, `Presentations.Open(path,
  ReadOnly=-1, Untitled=0, WithWindow=0)`, `SaveAs(out, 32)`, close only that presentation;
  quit the app only if this script started it).
- soffice: `soffice --headless --convert-to pdf --outdir`; find soffice on PATH or the default
  install paths on both OSes. Print a stderr note that fonts may be substituted (not final evidence).
- auto: powerpoint if available, else soffice; on mac fall back to soffice if the screen is
  locked (check via `ioreg`/`CGSessionCopyCurrentDictionary`-equivalent; a best-effort check is fine).
Prints the produced paths, one per line.

## animate

Generalisation of an earlier one-deck script (proven: PowerPoint opened the
result without repair). Plan YAML:
```
defaults: {transition: fade, dur: 0.7, build: fade, gap_ms: 100}
slides:
  2: {transition: push, dur: 0.8, builds: [{shapes: [5,6,7], effect: wipe, dir: left}]}
  4: {builds: [{shapes: [9], effect: wipe, dir: left}, {shapes: [10, 11]}]}
```
Builds are "After Previous", auto. `click: true` on a build makes it, and the builds after it, wait for a
click. `transition: morph` writes PowerPoint Morph by object with a fade fallback: a shape that must glide
needs the same name on both slides, best `!!name`. Only `ppt/slides/slideN.xml` members change;
every other zip member is copied with identical bytes, order and compress_type. Existing
`p:timing` on a slide is replaced only for slides named in the plan. `deck animate IN PLAN -o OUT`.

## push

`deck push WORK.pptx TARGET.pptx --expect-md5 MD5 [--backup-dir DIR] [--settle 60]`
1. md5(TARGET) must equal --expect-md5, else exit 1 "target moved", nothing written.
2. Backup TARGET to `<backup-dir or WORK's dir>/backups/<target stem> before push <YYYY-MM-DD HHMM>.pptx`.
3. Re-check md5(TARGET) right before copying; copy WORK over TARGET.
4. Poll md5(TARGET) every 5 s for --settle seconds; report each change (OneDrive/SharePoint
   re-stamps customXml after upload) and the final stable md5 as JSON
   `{pushed_md5, final_md5, backup, restamped: bool}`.
Never deletes anything.

## diff

`deck diff A.pptx B.pptx [--json]` — slide count, per-slide text diff (unified, by slide
position and, when counts differ, matched by title), and the list of zip members whose bytes
differ. Token-cheap review of what a change actually touched.

## Agent workflow (skill/SKILL.md, written by main)

```
step                     who (model)          sees images?
extract                  script               no
write spec.yaml          main (Opus/Sonnet)   no
apply + render + lint    plan-runner (Haiku)  no
visual triage            scout (Haiku)        sheet.png + flagged PNGs, fixed checklist -> JSON
confirm                  main                 only slides Haiku marked fail/unsure + final sheet
push                     main (user's go)     no
```

## Revisions after panel review (copilot, deepseek; codex quota-out) — these override the above

- **apply is atomic:** build in a temp file next to -o, reopen with python-pptx + zip check, then
  `os.replace` onto -o.
- **replace strategy:** needle inside one run → replace in that run. Needle split across runs →
  the replacement goes into the first touched run (its formatting wins), the needle's remainder
  is removed from the following runs, untouched text in those runs stays. Never crosses
  paragraphs; fields (`a:fld`) and hyperlinked runs are not edited (counted as skipped).
- **New ops:** `table_cell {slide, shape, row, col, text}` (1-based, keeps first run formatting);
  `add_slide {layout: name | index, after?, title?}`; `zorder {slide, shape, to: front|back}`;
  `rename {slide, shape, name}`; `alt_text {slide, shape, text}`. Charts/SmartArt data edits stay
  out of scope.
- **duplicate/import:** copy every rel of the slide whose target is an image or notes part;
  remap `r:embed`/`r:id`/`r:link`; dedupe identical media; keep `p:cNvPr` ids unique per slide.
  Slides containing a chart, diagram (SmartArt), OLE object, video/audio or external link →
  refuse with a clear message naming the shape (no silent partial copy). import: differing
  `sldSz` → refuse; layout = same name, else same `type`, else first layout, and print which.
  Notes text is carried over.
- **image replace:** png/jpg/gif only (svg/linked → refuse). `fit: contain` (default: shrink the
  frame to the new aspect inside the old frame, centred), `fill` (keep frame, set srcRect crop),
  `stretch`. Old media part dropped if no longer referenced. Alt text kept.
- **pagenums auto:** candidate = text exactly 1–3 digits, not in a table/group, in the bottom 20%
  of the slide, at the x shared by most slides (tol 0.05 in). `skip` refers to slide numbers
  *after* all earlier ops.
- **animate:** a planned slide without `transition` keeps its existing `p:transition`; `p:timing`
  replaced only on planned slides.
- **lint config:** `--config lint.yaml` with `min_font`, `overlap_min_frac` (default 0.10),
  `suppress: [{slide?, shape?, rule}]`. `small-font` is warn by default. Rotated shapes are
  excluded from `overlap`/`off-slide`. `overflow-est` uses 1.0 em for CJK/full-width chars and
  0.62 em for all-caps runs. `font-mix` ignores Symbol/Wingdings/Webdings and theme refs
  (`+mj-lt`, `+mn-lt`). `pagenum-seq` accepts any consistent start and skipped section slides.
- **Windows COM render:** temp dir under `%TEMP%`, absolute backslash paths, output dir
  pre-created, `DisplayAlerts = 1` (ppAlertsNone), attach via existing instance if running and
  never quit it; per-call timeout in the Python caller (kill only a POWERPNT.EXE this run
  started); release COM refs. Untested on mac → handoff `not_verified`.
- **push:** keep the proven md5-guard-then-copy flow (atomic temp+rename inside a OneDrive folder
  would upload the temp file); the TOCTOU window is the copy itself, documented.

## Revision 2 — charts, SmartArt, media are copied, not refused (user decision 2026-10-21)

Supersedes the "refuse" sentence in the revisions above. duplicate/import use one **generic
part-graph clone** in merge.py, so any object type is handled the same way:

```
clone(slide_part, src_pkg -> dst_pkg):
  new slide part: next free /ppt/slides/slideN.xml, slide XML copied verbatim
  for rel in slide.rels (keep the SAME rId values, so r:id/r:embed/r:link in XML stay valid):
    external (hyperlink, linked media)      -> same external target
    slideLayout                             -> mapped layout in dst (name, else type, else first)
    notesSlide                              -> new notes part (notes master of dst), text kept
    slide (action links to other slides)    -> drop the action (warn) on import; keep on duplicate
    image / media / video / audio           -> same package: reuse the part
                                               other package: copy, dedupe by sha1 of blob
    anything else (chart, chartStyle, chartColors, embedded xlsx/package, diagramData,
    diagramLayout, diagramQuickStyle, diagramColors, diagramDrawing, oleObject, ...)
                                            -> deep clone recursively: new partname = same
                                               directory + next free index of the same stem,
                                               same content type, its own rels cloned by the
                                               same rules (rIds preserved), shared targets
                                               cloned once per operation (memo by source partname)
  register content-type Override for every new partname (or rely on Default by extension)
  regenerate p14:creationId val (random uint32) on the new slide; keep p:cNvPr ids (slide-local)
  presentation.xml sldIdLst: new p:sldId id = max+1, r:id to the new slide part
```
Native PowerPoint routes (COM `InsertFromFile`/`Duplicate`, AppleScript copy/paste) are NOT used:
mac AppleScript has no verified insert command (scout research 2026-10-21). PowerPoint is used
only as the validator: the [heavy] test opens the result and checks there is no repair prompt.
