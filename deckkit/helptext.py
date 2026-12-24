"""`deck help [topic]`: on-demand reference moved out of the agent skill (skills/deck/SKILL.md)
so the skill stays small. Plain text, one entry per topic."""

TOPICS = {}

TOPICS["ops"] = """\
deck help ops - spec ops for `deck apply IN.pptx SPEC.yaml -o OUT.pptx [--dry-run]`
Full field table: DESIGN.md § apply. Ops run in order; on any error nothing is written.
Slide refs: a number or {title: "substring"}, resolved after earlier ops.

ops:
  - {op: set_text, slide: 3, shape: title, text: "Battery bank"}
  - {op: replace, find: "VRLA", replace: "Lead-acid", slides: "4-6"}      # expect: n = exact match count
  - {op: import, from: other.pptx, slides: "2", at: 5}      # charts/SmartArt/video copied
  - {op: duplicate, slide: 4, after: 4}
  - {op: remove_shape, slide: 4, shape: [6, 7]}
  - {op: image, slide: 7, shape: 9, path: chart.png, fit: contain}
  - {op: pagenums, rule: auto}
  - {op: animate, plan: anim.yaml}
others: notes, order, delete, move, font (see DESIGN.md § apply).
"""

TOPICS["review"] = """\
deck help review - who looks at which image (keep image tokens low)

  image                                   who            why
  sheet.png (12 thumbs/image)             Haiku scout    spot gross breakage cheaply
  PNGs printed by `lint --png-dir`        Haiku scout    check each finding visually
  slides Haiku says fail/unsure           main           Haiku misses fine detail (thin arrows, 1-char clips)
  `--crop` zoom of a region               main           arrow-to-box, clipped label

Haiku brief (scout), verbatim checklist - return JSON only:
  [{slide, verdict: ok|fail|unsure, issues: ["text clipped", "overlap", "off-slide",
    "unreadable contrast", "empty area", "misaligned"]}]
Tell it: unsure when in doubt; never guess content.
Slides with an `anim:` line in deck.md are rendered with every build step on top of each other:
tell Haiku which slides those are, and treat overlap there as intended unless the anim steps say
otherwise.
Opus verifies whatever Haiku returns fail/unsure; ok slides are trusted unless lint has an `error`
on them.
"""

TOPICS["engines"] = """\
deck help engines - `deck render --engine auto|powerpoint|soffice`

- Draft rounds: --engine auto (PowerPoint on mac/Windows; soffice if PowerPoint is unavailable
  or the mac screen is locked - fonts may be substituted).
- Before any handover or push: --engine powerpoint on the exact final file. If PowerPoint shows
  a prompt or stalls, wait for the user (up to 20 min); never kill it.
- macOS: PowerPoint only ever reads and writes a per-run folder inside its own container (any
  other folder raises "Grant File Access"). If macOS denies deckkit the container ("Operation not
  permitted"), --engine powerpoint fails and --engine auto falls back to soffice.
  DECKKIT_PPT_DIR is only deckkit's own staging folder; PowerPoint never sees it.
"""

TOPICS["push"] = """\
deck help push - `deck push v2.pptx <shared> --expect-md5 <md5 of the file you copied>`

Refuses when the shared file's md5 differs from --expect-md5 (someone edited it): fetch again,
re-apply the spec on the new base, re-render. It backs up before copying and reports
SharePoint/OneDrive re-stamps (restamped: true is normal). Get the md5 with `deck md5 FILE`.
Push only on the user's go.
"""


def usage():
    names = ", ".join(TOPICS)
    return f"usage: deck help [topic]   topics: {names}"


def show(argv):
    """Print a topic (or the topic list). Return an exit code."""
    if not argv:
        print(usage())
        for name, text in TOPICS.items():
            print(f"  {name:<8} {text.splitlines()[0].split(' - ', 1)[-1]}")
        return 0
    if argv[0] in ("-h", "--help"):
        print(usage())
        return 0
    text = TOPICS.get(argv[0])
    if text is None:
        import sys
        print(f"deck help: unknown topic {argv[0]!r}\n{usage()}", file=sys.stderr)
        return 2
    print(text, end="")
    return 0


def show_json(argv):
    """`deck help [topic] --format json` -> (envelope dict, exit code)."""
    from deckkit.envelope import envelope
    if not argv or argv[0] in ("-h", "--help"):
        topics = [{"name": n, "summary": t.splitlines()[0].split(" - ", 1)[-1]} for n, t in TOPICS.items()]
        return envelope(True, "OK", usage(), {"topics": topics}), 0
    text = TOPICS.get(argv[0])
    if text is None:
        import sys
        print(f"deck help: unknown topic {argv[0]!r}\n{usage()}", file=sys.stderr)
        return envelope(False, "NOT_FOUND", f"unknown topic {argv[0]!r}", {"topics": list(TOPICS)}), 6
    return envelope(True, "OK", f"topic {argv[0]}", {"topic": argv[0], "text": text}), 0
