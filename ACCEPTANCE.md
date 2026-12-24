# deckkit acceptance checklist (quality mode)

Tests are written from this list only (public CLI / `main(argv)` and output files), never from the
implementation. "Fixture" = a deck built inside the test with python-pptx under tmp_path.
PowerPoint-dependent checks are marked [heavy] and skip cleanly when PowerPoint is absent.

## General
- G1 Every command: input file bytes unchanged after the run (md5 before == after).
- G2 `deck <cmd> --help` exits 0; unknown command exits 2.
- G3 Output to `-o` path equal to input path is refused (exit 2), input untouched.
- G4 Every pptx output opens with python-pptx and passes `zipfile.testzip()`; no duplicate zip
  member names; every relationship target inside the package exists.

## extract
- E1 Lists every slide as `## S<n>` with title, every top-level shape as `#<id> "<name>"` with
  geometry `(x,y wxh)` in inches matching python-pptx within 0.01 in.
- E2 Bullet levels shown by indentation; tables rendered as Markdown rows; pictures, charts and
  groups (children indented) identified by kind.
- E3 Notes text included unless `--no-notes`; `--slides 2,4` limits output to those slides.
- E4 `--json` holds the same shapes/ids/text as the Markdown.
- E5 Output for a 30-slide text deck is at most ~25% of the bytes of the slide XML it describes.

## apply
- A1 Each op in DESIGN § apply works on a fixture and changes only what it targets: other slides'
  XML unchanged byte-for-byte (compare via zip member bytes) for single-slide ops.
- A2 set_text keeps the first run's font size/bold/color per paragraph.
- A3 replace works when the needle is split across runs in one paragraph.
- A4 Any failing op (bad slide/shape ref, ambiguous title) → exit nonzero, no output file.
- A5 `--dry-run` writes nothing and prints one line per op.
- A6 duplicate + image (replace) + import: the copied/new pictures render (image part exists,
  rel resolves, bytes equal to source image); importing the same slide twice does not collide.
- A7 order/delete leave no orphaned slide parts referenced from presentation.xml.
- A8 pagenums auto renumbers digit-only boxes 1..N, honours skip and start; refuses (nonzero)
  if a slide has ≠1 candidate box and is not skipped.
- A9 [heavy] A deck after duplicate+import+image+animate opens in PowerPoint without the repair
  prompt (render succeeds and page count = slide count).

## lint
- L1 Each rule fires on a fixture built to violate it and stays silent on a clean fixture
  (title + body + picture, no overlap, 18 pt).
- L2 No `overlap` for: full-slide background picture under text, children of one group,
  text on top of a shape it is centred in (a label inside a box) — documented exemptions.
- L3 `--pdf` overflow-pdf fires when text is forced past its box (autofit off, long text in a
  small box) and not on the clean fixture (PDF from soffice is acceptable for tests).
- L4 `--json` schema `{slide, shape_id, rule, severity, msg}`; exit 1 iff any error.
- L5 `--png-dir` prints only flagged slides' PNG paths.

## render
- R1 soffice engine: PDF page count = slide count; one PNG per slide named `<stem>-NN.png`.
- R2 `--slides 2,3` → PDF with exactly 2 pages, from a copy (input untouched).
- R3 `--sheet` → sheet.png with ≤12 thumbnails each; 13 slides → sheet.png + sheet-2.png.
- R4 `--crop` produces an image whose aspect equals the requested rectangle's.
- R5 [heavy] powerpoint engine on mac: works with another presentation open and leaves that
  presentation open and unmodified; no "Grant File Access" prompt (container path).
- R6 Windows path: PowerShell script is syntactically valid (`-Command` parse) — logic untested
  on mac; listed under not_verified.

## animate
- N1 Only `ppt/slides/slideN.xml` of planned slides differ; all other members identical bytes,
  same order, same compress_type.
- N2 Every `spid` in the timing tree refers to an existing shape id on that slide; cTn ids unique
  per slide; unknown shape id in the plan → nonzero exit, no output.
- N3 Re-running animate on its own output with the same plan gives identical slide XML (idempotent).

## push
- P1 Wrong --expect-md5 → exit 1, target and backup dir untouched.
- P2 Success → backup equals old target bytes; target equals WORK bytes; JSON fields present.
- P3 Target changed between check and copy (simulated) → exit 1, target not overwritten.
- P4 Nothing is ever deleted.

## diff
- D1 Identical files → no slide diffs, no changed members.
- D2 One text edit on slide 3 → only S3 reported, and only that slide's member listed.
- D3 Inserted slide → reported as added, other slides matched by title, not shown as all-changed.

## Cost (the point of the tool)
- C1 SKILL.md workflow: a typical "fix layout on slides 4–6" round needs no raw XML reads and at
  most: sheet.png + flagged PNGs for Haiku, and only Haiku-flagged PNGs for main.

## Added after panel review
- A10 apply is atomic: an op failing after earlier ops succeeded leaves no -o file and no temp file.
- A11 replace with a needle split over 3 runs keeps the first run's formatting and the text
  outside the needle in runs 2–3; hyperlinked runs untouched.
- A12 table_cell, add_slide, zorder, rename, alt_text each work on a fixture.
- A13 duplicate (same deck) and import (other deck) of slides holding a chart (python-pptx
  add_chart), a video (add_movie with poster), and a synthetic "diagram" part graph (five parts with
  the SmartArt content types and relationship types, chained rels): every reachable part is
  present in the output, no partname is duplicated, each cloned chart/diagram part is a NEW part
  (not shared with the source slide), the chart's embedded workbook is cloned too and its
  c:externalData r:id resolves, media blobs are byte-equal and (on import of the same file twice)
  deduplicated, every rel target exists, [Content_Types].xml covers every part, and python-pptx
  reads the copied chart's series values equal to the source's.
- A13h [heavy] the same outputs plus the real chart slide of the W43 V1 deck (path given in the
  test via env DECKKIT_REAL_DECK, skip if unset) open in PowerPoint without repair and render
  page count = slide count.
- A14 import from a 4:3 deck into a 16:9 deck → refused.
- A15 image replace `contain` keeps the new image's aspect (±1%) inside the old frame; replaced
  media part removed when unreferenced.
- A16 pagenums auto ignores a "2024" in body text and digits inside tables.
- N4 A planned slide without a transition key keeps its existing transition XML.
- L6 suppress entries in --config silence exactly the matching findings.
- L7 CJK text box that fits (rendered) is not flagged by overflow-est.

## Hardening (approved 2026-10-21, D8; implemented 2026-10-22)
Same test rules as above. [heavy] = needs PowerPoint, skips cleanly without it; [manual] = user check.
Render notes from implementation: PowerPoint only ever reads/writes a per-run folder inside its sandbox
container, `DECKKIT_PPT_DIR` is deckkit-side staging only (D14); the H11 fixture corrupts `a:off/@x`, which
really triggers the repair prompt (D15); heavy tests quit any PowerPoint they started (D16).

### Bugs (confirmed with repro)
- H1 (F1) image replace (png/jpg/gif) on a pic whose a:blip has an asvg:svgBlip ext: output pic has
  no svgBlip, no `.svg` member is left unreferenced, G4 holds. SVG as the new image stays refused.
- H2 (F2, critical) delete/order dropping a slide that another slide hyperlinks to
  (ppaction://hlinksldjump, also custom-show refs): G4 holds incl. no duplicate zip member names;
  extract shows exactly the kept slides in the requested order with their own titles; the link rel
  and its a:hlinkClick/action are removed while the shape stays; stderr warns `S<n> #<id>` of the
  link source; --dry-run prints the same warning and writes nothing.
- H3 Every pptx writer (apply, animate, merge/import) refuses to save (exit nonzero, no -o file)
  when the package would contain duplicate member names or a rel target that does not exist.
- H4 p14:sectionLst stays consistent after delete, order, duplicate, add_slide, import: every
  sldId listed exists, every slide is listed exactly once; a new slide joins the section of the
  slide it was inserted after.

### Hostile / odd input (no traceback anywhere)
- H5 For every command x every corpus input (valid decks, truncated zip, random bytes, CFB/OLE
  file = encrypted or legacy .ppt, entity-bomb XML, zip bomb, missing file): exit code in {0,1,2},
  stderr has no `Traceback (most recent call last)`, G1 holds. CFB input says "encrypted or
  legacy .ppt" (not "Package not found").
- H6 Zip limits: input with total uncompressed size > 512 MB, any member > 256 MB, > 10 000 members,
  or ratio > 200:1 on a member > 10 MB is refused before parsing (exit 2), peak RSS < 300 MB.
- H7 Linked (TargetMode=External) images/media/OLE: duplicate and import keep the external rel
  unchanged and do not try to copy a part; image replace on a linked pic is refused with a message.
- H8 Locked/unwritable target: apply -o into a read-only dir or onto a file whose write fails
  -> exit 1, no partial or zero-byte output, no temp file left; push into a read-only target
  -> exit 1, target and backup untouched.

### Render (PowerPoint lifecycle; user rule 2026-10-21)
- H9 `render --engine auto` prints `engine: <powerpoint|soffice> (<reason>)` on stderr.
- H10 Before PowerPoint opens a deck, render runs the same package check as H3/H5; a deck that
  fails it goes to soffice (or exit 1 with --engine powerpoint) and never reaches PowerPoint.
- H11 [heavy] PowerPoint export has a timeout (default 60 s); on timeout or a repair/alert dialog
  render closes PowerPoint's copy, falls back to soffice (auto) or exits 1, and no osascript or
  PowerPoint process started by deckkit stays alive.
- H12 [heavy] If PowerPoint was not running before render, it is not running after; if it was,
  every presentation the user had open is still open and unmodified (R5) and the export copy is
  closed. The export folder holds no leftover files (incl. `~$` lock files).

### Quality on real decks
- H13 lint on W38 and W43 (fixtures by env path, skip if unset): every non-small-font finding
  matches a committed ground-truth JSON (rule, slide, shape_id, verdict TP/FP); 0 findings with
  verdict FP; the "flagged slides" set in --png-dir mode = slides with an error or a non-small-font
  warn (today scout sees 12/15 flagged on W38 with 1 such finding -> mismatch to resolve).
- H14 import maps layout by exact name -> same layout type -> first layout, one stderr warning per
  fallback; notes copied; no source slideMaster/theme part added.
- H15 set_text / replace on W43 slides: untouched runs keep every a:rPr attribute; [heavy] render
  diff (150 dpi, per-channel delta > 32) changes no pixel outside the target bbox + 4 px.
- H16 CJK and RTL text through set_text/replace/extract round-trips byte-equal.

### Added after user review (2026-10-21)
- H2 behavior decided: remove the link, keep the shape, warn (user: "keep it functioning").
- H17 `deck check <pptx> [--json]`: exit 0 on a clean deck, 1 with findings. Checks: zip member
  duplicates, every rel target exists, [Content_Types] covers every part, rId unique per part and
  every r:id/r:embed/r:link used in XML exists in that part's rels, unique shape ids per slide,
  unique sldId/sldMasterId, notes slide <-> slide back-refs, sectionLst ids exist, and a
  PowerPoint-repair denylist (empty p:txBody, colour not 6 hex digits, NaN/inf numbers, two
  a:tableStyleId in one a:tblPr). Each check fires on a fixture built to violate it.
  Also: every slide has exactly one slideLayout rel; no [Content_Types] Override for a missing
  part; every sldId >= 256; prstGeom/@prst is a valid ST_ShapeType value.
  apply/animate/import run `check` on their output before saving (supersedes H3 wording).
- H18 `deck check --xsd`: validates slide/layout/master XML against the ECMA-376 transitional
  schemas, downloaded from the official ECMA-376 distribution (NOT copied from the Anthropic
  skill: its LICENSE is proprietary), vendored with their licence note; with `--baseline IN.pptx` reports only errors not in IN (without it: all errors), exit 1 on any
  reported error; the pre-save check in apply/animate/import is H17 only (no XSD); so real decks with
  pre-existing schema noise pass. Every output of the existing acceptance fixtures passes.
- H19 add_slide accepts `layout: "<name>"` (exact name) as well as the current form; unknown
  name -> nonzero exit listing available layout names.

- H20 replace accepts `expect: <n>`: if the needle matches a different number of times on the
  targeted slides, exit nonzero, no output (source: skillsaas/microsoft-powerpoint --expect).
- H21 new lint rules, each firing on a violating fixture and silent on the clean one:
  `stretched-image` (picture aspect differs from its image's pixel aspect by >5% without crop; was 2%, raised after W43 S2 #15 at 3% looked identical — D12),
  `no-alt-text` (picture/chart without descr; info severity, not flagged),
  `empty-placeholder` (placeholder with no text that shows prompt text in slideshow-less render),
  `low-contrast` (text colour vs its fill/background contrast ratio < 3:1 when both are explicit
  solid colours). Source: PeterKalmstrom/claude-powerpoint-skill lint_deck.py.
- H22 overflow-est measures text with the real font's glyph widths (fontTools) when the font file
  is found on the system, else falls back to today's estimate; a fixture whose text fits only
  with real widths (narrow font) is not flagged; one that overflows with real widths is.
  Source: knorq-ai/pptx-mcp-server font_source="real".

### Not gates
- M1 [manual] animated deck plays in PowerPoint slideshow: script listing slide, click count,
  expected effect. Status: cancelled (user 2026-10-22: human check too expensive).
- M2 [manual] Windows `pytest -m heavy` on the PC; handed off (vault doc pc-deckkit-m2-handoff).
- Ops: stale worktrees removed 2026-10-22 (user); `deckkit/__main__.py` added.
