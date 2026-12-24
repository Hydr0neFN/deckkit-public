---
name: deck
description: Cheap PowerPoint (.pptx) editing loop with the deckkit CLI — extract a compact Markdown view, change the deck through a YAML spec, render, lint, and look only at flagged slides (Haiku first). Use for any edit, review, merge, renumber, animation or push of an existing .pptx deck. Not for building a brand-new deck from scratch with heavy design (use the pptx skill), though deckkit still renders and lints its output.
---

# deck — token-cheap PowerPoint work

`deck` = `~/Mac/tools/deckkit/.venv/bin/deck` (Windows: `%USERPROFILE%\tools\deckkit\.venv\Scripts\deck.exe`).
Never read slide XML, never hand-write a one-off python-pptx script for an op deckkit has, and
never open every slide image. When an op is missing, add it to deckkit (DESIGN.md) rather than
writing a throwaway script.

Details on demand (not loaded here): `deck help ops` (spec ops), `deck help review` (image triage
table + Haiku brief), `deck help engines` (render engines, macOS container), `deck help push`.

## Loop

```
1 copy      live/shared deck -> work dir (never operate on the shared file)
2 extract   deck extract work.pptx -o deck.md          read deck.md, not the pptx
3 spec      write spec.yaml (ops: [{op: ..}])           main model, no images
4 apply     deck apply work.pptx spec.yaml -o v2.pptx --dry-run, then for real
5 render    deck render v2.pptx -o out --sheet [--slides changed]
6 lint      deck lint v2.pptx --pdf out/v2.pdf --png-dir out/png --json
7 triage    Haiku scout: sheet.png + flagged PNGs -> JSON verdicts
8 confirm   main opens ONLY slides Haiku marked fail/unsure (+ final sheet once)
9 diff      deck diff work.pptx v2.pptx                 what really changed
10 push     deck push v2.pptx <shared> --expect-md5 <md5 of step 1>   only on the user's go
```

Steps 4–6 are mechanical: hand them to `builder` with the exact commands when the
session is busy; it returns exit codes, lint JSON and the PNG paths.

## Rules

- Images: Haiku scout looks first (sheet.png and the PNGs lint printed), always with the fixed JSON
  checklist from `deck help review` (tell it: `unsure` when in doubt, never guess content); main opens ONLY slides Haiku marks `fail`/`unsure` (Haiku misses
  fine detail); `ok` slides are trusted unless lint has an `error` on them. Slides with an `anim:`
  line in deck.md render with all build steps stacked: tell Haiku; overlap there is intended unless the anim steps say otherwise.
- Render: draft rounds `--engine auto` (may fall back to soffice, fonts substituted); before any handover or push `--engine powerpoint` on the exact
  final file. If PowerPoint shows a prompt or stalls, wait for the user (up to 20 min); never kill it.
- Spec: slide refs are a number or `{title: "substring"}`, resolved after earlier ops; always
  `--dry-run` first. Shape: `{op: set_text, slide: 3, shape: title, text: "..."}`; other ops via `deck help ops`.
- Push: `deck push` refuses when the shared file's md5 differs from `--expect-md5` (someone edited
  it): fetch again, re-apply the spec on the new base, re-render (`restamped: true` in the result is normal). Push only on the user's go.
