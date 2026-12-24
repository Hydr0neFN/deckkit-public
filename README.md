**English** · [繁體中文](README.zh-TW.md)

# deckkit

Each time I asked Claude to fix my slides, it wrote one more throwaway python-pptx script, re-read the XML and looked at pictures of every slide. `deck` turns those chores into fixed commands: the model reads a short Markdown view of the deck, writes a small YAML spec, and opens images only for the slides that a rule-based check complains about. On the demo deck below, that Markdown view is 2 KB; the slide XML it describes is 14 KB.

![Contact sheet of an eight-slide demo deck: slide 5 has two text boxes printed over each other, slide 7 has a box hanging toward the right edge](docs/img/demo-sheet.png)

*A contact sheet from `deck render --sheet` (LibreOffice engine), on a deck with invented content and two faults planted in it.*

```
$ deck lint demo.pptx --pdf out/demo.pdf --png-dir out/png
S4 #3 info no-alt-text: #3 "Chart 2" (chart) has no alt text
S5 #3 warn overflow-pdf: #3 "TextBox 2": 6 rendered text span(s) outside its box (up to 2.22 in past the bottom edge), e.g. 'before the next build.'
S7 #4 error off-slide: #4 "TextBox 3" extends beyond the slide edge (right 1.67 in)
S8 #4 warn small-font: #4 "TextBox 3" has text at 9 pt < 12 pt: 'Dates assume no rework'
out/png/demo-05.png
out/png/demo-07.png
```

The last two lines are the point. Only slides 5 and 7 need a pair of eyes. A missing alt text or a small font on its own does not earn an image.

## The loop

```mermaid
flowchart TD
  A["extract: a Markdown view<br/>of a copy of the deck"] --> B["model writes spec.yaml<br/>(no images)"]
  B --> C["script: apply, render, lint"]
  C -->|"flagged slides only"| D["small model looks,<br/>main model only if it is unsure"]
  C --> E["diff, then push<br/>when I say so"]
  D --> E
```

It works on a copy, and `push` is the only step that touches the shared file. The workflow lives in [`skill/SKILL.md`](skill/SKILL.md), a Claude skill that goes in `~/.claude/skills/deck/`. It stays short on purpose: the long reference tables are loaded only when asked for, with `deck help ops|review|engines|push`. Editing steps without judgement (apply, render, lint) can be handed to a cheaper agent with the exact commands.

## Commands

| command | what it does |
|---|---|
| `extract` | pptx to compact Markdown or JSON |
| `apply` | run a YAML list of edit ops (text, replace, move, images, tables, slide order, import from another deck, animations, ...) |
| `lint` | layout and text checks, 12 rules, no model |
| `render` | PDF, PNGs and a contact sheet |
| `animate` | add transitions and builds from a plan |
| `diff` | per-slide text diff and the list of zip members that changed |
| `check` | package validator: rels, ids, things that make PowerPoint ask to repair, `--xsd` |
| `push` | copy onto a shared file only if its md5 is still the one you started from, with a backup |
| `md5` | print the md5 of files |
| `help` | the on-demand reference |

Add `--format json` to any of them to get one JSON envelope on stdout ([`docs/cli-json.md`](docs/cli-json.md)). `python -m deckkit` is the same as `deck`. The full op table and rule table are in [`DESIGN.md`](DESIGN.md).

This is what the model reads in place of XML. Positions are in inches, and `anim:` gives the click order:

```text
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
anim: [load] in #7 · [click 1] in #9, out #7  (static render overlays all steps)
notes: Speaker text...
```

## Three things the real decks taught me

**The lint cried wolf on every slide.** My decks use plain text boxes as titles, so `no-title` fired everywhere, and all 15 slides of the first deck were flagged. That defeats the whole idea. After the rules were fixed, 2 slides were flagged.

![Before and after the rule fixes: flagged slides 15 to 2, findings 68 to 39, no-title 29 to 2, overflow-pdf 16 to 0](docs/img/lint-first-run.png)

**A covered drawing that was not covered.** The first trial reported a photo sitting on top of an exploded-view drawing. The deck was fine: the photo was animated, and a static render stacks every build step. `extract` now prints the `anim:` line, and the image reviewer is told which slides have it.

**PowerPoint on macOS only likes its own sandbox.** Give it a file anywhere else and macOS raises "Grant File Access"; if PowerPoint was already open, the pending dialog makes later opens fail with error -9074 until somebody clicks. So `render` copies the deck into a per-run folder inside PowerPoint's container, exports there, copies the PDF out and deletes the folder. It quits PowerPoint only if it started it.

## Install

```
pip install -e .
deck --help
```

Python 3.10 or newer (python-pptx, lxml, PyMuPDF, PyYAML, Pillow, fontTools). Rendering needs Microsoft PowerPoint, or LibreOffice `soffice` for drafts (fonts may be substituted, so look at the PowerPoint export before handing a deck over). Everything except the PowerPoint backend is pure Python. That backend uses `osascript` on macOS and PowerShell COM on Windows; **the Windows one has never been run on Windows.**

## What it will not do to your deck

- Input files are never modified. Output goes to `-o`, written through a temp file.
- A writer refuses to save if the result has package damage that the input did not have.
- `push` stops if the shared file changed since you copied it, and keeps a backup when it does write.
- Hostile or broken input is refused before parsing: encrypted or legacy `.ppt`, more than 10 000 zip members, a member over 256 MiB, over 512 MiB in total, or a member over 10 MiB compressed more than 200:1. The sizes are checked against what really inflates, so a lying zip header does not help.
- Exit codes: 0 fine, 1 findings or refused, 2 bad usage or unreadable input. Set `DECKKIT_DEBUG=1` for a traceback.

Details: [`DESIGN.md`](DESIGN.md) § Input safety.

## Tests

```
pytest
```

700 passed and 20 skipped on my Mac on 2026-12-24 (LibreOffice installed; the skipped ones need real PowerPoint or a real deck). Tests are written from [`ACCEPTANCE.md`](ACCEPTANCE.md) against the CLI and its output files, and build their decks on the fly, so there are no binary fixtures in git.

Markers: `heavy` needs PowerPoint (opt in with `DECKKIT_HEAVY=1`), `soffice` needs LibreOffice. The real-deck tests read `DECKKIT_W38`, `DECKKIT_W43` and `DECKKIT_REAL_DECK` and skip when those are unset.

## Still open

- The Windows render run (`pytest -m heavy` on a Windows PC) has not happened.
- I dropped the manual slideshow check of animations (2026-10-22): it cost too much human time.
- Editing the data inside charts and SmartArt is out of scope. They are copied whole by `duplicate` and `import`.
- `replace` does not reach across paragraphs and leaves fields and hyperlinked runs alone.

## License

MIT License, see [LICENSE](LICENSE). It does not cover the vendored schemas below.

The vendored XSDs in `deckkit/schemas/` are copyright Ecma International, distributed by Ecma at no charge as part of the ECMA-376 standard (5th edition, December 2016, Transitional schemas); see the Ecma page linked in [`deckkit/schemas/README.md`](deckkit/schemas/README.md) for its copyright and patent policy.
