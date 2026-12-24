"""deck diff A.pptx B.pptx [--json] [--exit-code]

Token-cheap review of what a change touched: slide counts, a unified text diff per slide, and the
zip members whose bytes differ. Slides are paired by position; when the slide counts differ they
are paired by title (inserted/removed slides are reported as added/removed, not as all-changed).
"""
import argparse
import difflib
import json
import sys
import zipfile
from pathlib import Path

from pptx.enum.shapes import MSO_SHAPE_TYPE

from deckkit import util



def _shape_lines(shape, prefix=""):
    name = prefix + (shape.name or "")
    out = []
    if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
        for ch in shape.shapes:
            out.extend(_shape_lines(ch, name + "/"))
        return out
    if getattr(shape, "has_table", False) and shape.has_table:
        for row in shape.table.rows:
            cells = [c.text_frame.text.replace("\n", " / ") for c in row.cells]
            out.append(f"[{name}] | " + " | ".join(cells) + " |")
        return out
    if getattr(shape, "has_chart", False) and shape.has_chart:
        return [f"[{name}] chart"]
    if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
        return [f"[{name}] picture"]
    if shape.has_text_frame:
        for p in shape.text_frame.paragraphs:
            text = "".join(r.text for r in p.runs) if p.runs else p.text
            if text.strip():
                out.append(f"[{name}] " + "  " * p.level + text)
    return out


def slide_lines(slide):
    lines = []
    for sh in slide.shapes:
        lines.extend(_shape_lines(sh))
    if slide.has_notes_slide:
        tf = slide.notes_slide.notes_text_frame
        for ln in (tf.text if tf is not None else "").splitlines():
            if ln.strip():
                lines.append("[notes] " + ln)
    return lines


def load_slides(path):
    prs = util.load(path)
    return [{"title": util.slide_title(s), "lines": slide_lines(s)} for s in prs.slides]


def pair_slides(ta, tb):
    """-> list of (i or None, j or None), 0-based. Equal counts: by position. Otherwise by title."""
    if len(ta) == len(tb):
        return [(i, i) for i in range(len(ta))]
    # untitled slides never match each other by key, only through the 'replace' pairing below
    ka = [t or f"\0a{i}" for i, t in enumerate(ta)]
    kb = [t or f"\0b{i}" for i, t in enumerate(tb)]
    pairs = []
    for op, a0, a1, b0, b1 in difflib.SequenceMatcher(None, ka, kb, autojunk=False).get_opcodes():
        if op == "equal":
            pairs += [(a0 + k, b0 + k) for k in range(a1 - a0)]
        else:
            n = min(a1 - a0, b1 - b0) if op == "replace" else 0
            pairs += [(a0 + k, b0 + k) for k in range(n)]
            pairs += [(i, None) for i in range(a0 + n, a1)]
            pairs += [(None, j) for j in range(b0 + n, b1)]
    return pairs


def unified(la, lb):
    out = list(difflib.unified_diff(la, lb, lineterm="", n=1))
    return out[2:]  # drop the ---/+++ file header


def diff_slides(sa, sb):
    entries = []
    for i, j in pair_slides([s["title"] for s in sa], [s["title"] for s in sb]):
        if i is None:
            entries.append({"status": "added", "a": None, "b": j + 1, "title": sb[j]["title"],
                            "diff": ["+" + ln for ln in sb[j]["lines"]]})
        elif j is None:
            entries.append({"status": "removed", "a": i + 1, "b": None, "title": sa[i]["title"],
                            "diff": ["-" + ln for ln in sa[i]["lines"]]})
        else:
            d = unified(sa[i]["lines"], sb[j]["lines"])
            if d or sa[i]["title"] != sb[j]["title"]:
                entries.append({"status": "changed", "a": i + 1, "b": j + 1,
                                "title": sb[j]["title"], "title_a": sa[i]["title"], "diff": d})
    return entries


def diff_members(pa, pb):
    with zipfile.ZipFile(pa) as za, zipfile.ZipFile(pb) as zb:
        na, nb = za.namelist(), zb.namelist()
        sa, sb = set(na), set(nb)
        changed = [n for n in na if n in sb and za.read(n) != zb.read(n)]
    return {"changed": changed, "added": [n for n in nb if n not in sa],
            "removed": [n for n in na if n not in sb]}


def render_text(res):
    out = [f"slides: A={res['slides_a']} B={res['slides_b']}"]
    for e in res["slides"]:
        a, b = e["a"], e["b"]
        where = {"added": f"B:S{b}", "removed": f"A:S{a}",
                 "changed": f"S{a}" if a == b else f"A:S{a} -> B:S{b}"}[e["status"]]
        title = f' "{e["title"]}"' if e["title"] else ""
        if e["status"] == "changed" and e.get("title_a") not in (None, e["title"]):
            title += f' (was "{e["title_a"]}")'
        out.append(f"== {where} {e['status']}{title}")
        out.extend(e["diff"])
    m = res["members"]
    if any(m.values()):
        out.append("members differing:")
        for kind in ("changed", "added", "removed"):
            out.extend(f"  {kind} {n}" for n in m[kind])
    if res["identical"]:
        out.append("no differences")
    return "\n".join(out)


def main(argv=None):
    ap = argparse.ArgumentParser(prog="deck diff", description=__doc__.split("\n\n")[0])
    ap.add_argument("a", help="base pptx")
    ap.add_argument("b", help="changed pptx")
    ap.add_argument("--json", action="store_true", help="machine-readable output")
    ap.add_argument("--exit-code", action="store_true", help="exit 1 when the files differ")
    args = ap.parse_args(argv)
    for p in (args.a, args.b):
        if not Path(p).is_file():
            print(f"not found: {p}", file=sys.stderr)
            return 2
    sa, sb = load_slides(args.a), load_slides(args.b)
    res = {"slides_a": len(sa), "slides_b": len(sb), "slides": diff_slides(sa, sb),
           "members": diff_members(args.a, args.b)}
    res["identical"] = not res["slides"] and not any(res["members"].values())
    print(json.dumps(res, ensure_ascii=False, indent=1) if args.json else render_text(res))
    return 1 if args.exit_code and not res["identical"] else 0


if __name__ == "__main__":
    sys.exit(main())
