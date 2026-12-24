"""deck apply IN.pptx SPEC.yaml -o OUT.pptx [--dry-run] — run a list of edit ops atomically.

SPEC: {ops: [{op: <name>, ...fields}]}, applied in order to an in-memory deck; slide refs are
resolved against the deck as it is at that op. Any error -> exit 1 and nothing is written.
"""
import argparse
import copy
import io
import os
import re
import sys
import tempfile
import zipfile
from pathlib import Path

import yaml
from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.shapes.picture import Picture
from pptx.text.text import Font
from pptx.util import Pt

from deckkit import check, merge
from deckkit.util import (EMU_PER_IN, NS, DeckError, load, load_yaml, parse_slide_list,
                          resolve_shape, resolve_slide)

A = "{%s}" % NS["a"]
P = "{%s}" % NS["p"]
R = "{%s}" % NS["r"]
SVG_BLIP = "{http://schemas.microsoft.com/office/drawing/2016/SVG/main}svgBlip"
IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".gif"}
OPS = {}


class OpError(Exception):
    pass


def op(fn):
    OPS[fn.__name__[3:]] = fn
    return fn


# -- field helpers ---------------------------------------------------------------------------------

def req(o, key):
    if key not in o:
        raise OpError(f"missing field {key!r}")
    return o[key]


def num(o, key, default=None):
    v = o.get(key, default)
    if v is None:
        return None
    if isinstance(v, bool) or not isinstance(v, (int, float)):
        raise OpError(f"{key}: expected a number, got {v!r}")
    return v


def emu(inches):
    return int(round(inches * EMU_PER_IN))


def slide_list(prs, ref):
    """list of ints or "3,5-7" -> validated 1-based numbers; None -> all slides."""
    n = len(prs.slides)
    if isinstance(ref, list):
        bad = [k for k in ref if isinstance(k, bool) or not isinstance(k, int) or not 1 <= k <= n]
        if bad:
            raise OpError(f"slide numbers out of range 1..{n}: {bad}")
        return ref
    return parse_slide_list(None if ref is None else str(ref), n)


def target(prs, o):
    idx, slide = resolve_slide(prs, req(o, "slide"))
    return idx, slide, resolve_shape(slide, req(o, "shape"))


def label(idx, shape):
    return f"S{idx} #{shape.shape_id} {shape.name!r}"


def sld_ids(prs):
    return prs.part._element.get_or_add_sldIdLst()


# -- text helpers ----------------------------------------------------------------------------------

def set_paragraphs(text_frame, items):
    """Replace all paragraphs; paragraph i keeps paragraph i's (else the last one's) pPr and
    first-run formatting. items: str or {text, level?, bold?}."""
    body = text_frame._txBody
    old = body.findall(A + "p")
    for i, item in enumerate(items):
        if isinstance(item, str):
            item = {"text": item}
        if not isinstance(item, dict) or "text" not in item:
            raise OpError(f"bad paragraph {item!r}")
        tpl = old[min(i, len(old) - 1)] if old else None
        p = etree.SubElement(body, A + "p")
        ppr = None if tpl is None else tpl.find(A + "pPr")
        if ppr is not None:
            p.append(copy.deepcopy(ppr))
        rpr = None if tpl is None else tpl.find(A + "r/" + A + "rPr")
        r = etree.SubElement(p, A + "r")
        if rpr is not None:
            rpr = copy.deepcopy(rpr)
            for link in rpr.findall(A + "hlinkClick") + rpr.findall(A + "hlinkMouseOver"):
                rpr.remove(link)  # formatting only; a copied hyperlink would leak to new text
            r.append(rpr)
        etree.SubElement(r, A + "t").text = str(item["text"])
        if "level" in item:
            if p.find(A + "pPr") is None:
                p.insert(0, etree.Element(A + "pPr"))
            p.find(A + "pPr").set("lvl", str(int(item["level"])))
        if "bold" in item:
            if r.find(A + "rPr") is None:
                r.insert(0, etree.Element(A + "rPr"))
            r.find(A + "rPr").set("b", "1" if item["bold"] else "0")
    for p in old:
        body.remove(p)


def text_items(o):
    if "paragraphs" in o:
        items = o["paragraphs"]
        if not isinstance(items, list) or not items:
            raise OpError("paragraphs: expected a non-empty list")
        return items
    return str(req(o, "text")).split("\n")


def _is_link(run):
    rpr = run.find(A + "rPr")
    return rpr is not None and (rpr.find(A + "hlinkClick") is not None
                                or rpr.find(A + "hlinkMouseOver") is not None)


def replace_in_paragraph(p, pattern, repl):
    """Replace inside groups of adjacent plain runs. Fields, breaks and hyperlinked runs end a
    group and are never edited. Returns the number of replacements."""
    groups, cur = [], []
    for child in p:
        if child.tag == A + "r" and not _is_link(child):
            cur.append(child)
        elif cur:
            groups.append(cur)
            cur = []
    if cur:
        groups.append(cur)
    total = 0
    for runs in groups:
        ts = [r.find(A + "t") for r in runs]
        texts = [(t.text or "") if t is not None else "" for t in ts]
        joined = "".join(texts)
        keep, insert = [True] * len(joined), {}
        for m in pattern.finditer(joined):
            if m.end() == m.start():
                continue
            insert[m.start()] = repl(m)
            for k in range(m.start(), m.end()):
                keep[k] = False
            total += 1
        if not insert:
            continue
        pos = 0
        for t, text in zip(ts, texts):
            new = "".join(insert.get(k, "") + (joined[k] if keep[k] else "")
                          for k in range(pos, pos + len(text)))
            pos += len(text)
            if t is not None and new != text:
                t.text = new  # the replacement lands in the run where the needle starts
    return total


# -- ops (each returns a one-line description, or (description, new Presentation)) -------------------

@op
def op_set_text(prs, o):
    idx, _, shape = target(prs, o)
    if not shape.has_text_frame:
        raise OpError(f"{label(idx, shape)} has no text frame")
    items = text_items(o)
    set_paragraphs(shape.text_frame, items)
    return f"set_text {label(idx, shape)}: {len(items)} paragraph(s)"


@op
def op_replace(prs, o):
    find, new = str(req(o, "find")), str(req(o, "replace"))
    if o.get("regex"):
        pattern, repl = re.compile(find), (lambda m: m.expand(new))
    else:
        pattern, repl = re.compile(re.escape(find)), (lambda m: new)
    expect = o.get("expect")
    if expect is not None and (isinstance(expect, bool) or not isinstance(expect, int)
                               or expect < 0):
        raise OpError(f"expect: expected a non-negative whole number, got {expect!r}")
    nums = slide_list(prs, o.get("slides"))
    count = sum(replace_in_paragraph(p, pattern, repl)
                for k in nums for p in prs.slides[k - 1]._element.iter(A + "p"))
    if expect is not None and count != expect:
        raise OpError(f"replace {find!r}: expect {expect} match(es), found {count} on slides "
                      f"{nums}; nothing written")
    return f"replace {find!r} -> {new!r}: {count} replacement(s) on slides {nums}"


@op
def op_notes(prs, o):
    idx, slide = resolve_slide(prs, req(o, "slide"))
    tf = slide.notes_slide.notes_text_frame
    if tf is None:
        raise OpError(f"S{idx}: notes slide has no body placeholder")
    tf.text = str(req(o, "text"))
    return f"notes S{idx}"


@op
def op_order(prs, o):
    keep = req(o, "keep")
    if not isinstance(keep, list) or not keep or len(set(keep)) != len(keep):
        raise OpError("keep: expected a non-empty list of distinct slide numbers")
    keep = slide_list(prs, keep)
    ids = list(sld_ids(prs))
    merge.remove_slides(prs, [sld_id for k, sld_id in enumerate(ids, 1) if k not in keep])
    for sld_id in (ids[k - 1] for k in keep):
        sld_ids(prs).remove(sld_id)
        sld_ids(prs).append(sld_id)
    merge.sync_sections(prs)
    return f"order: keep {keep} (dropped {len(ids) - len(keep)})"


@op
def op_delete(prs, o):
    nums = slide_list(prs, req(o, "slides"))
    ids = list(sld_ids(prs))
    merge.remove_slides(prs, [ids[k - 1] for k in sorted(set(nums))])
    return f"delete slides {sorted(set(nums))}"


@op
def op_duplicate(prs, o):
    idx, _ = resolve_slide(prs, req(o, "slide"))
    after = o.get("after")
    if after is not None and (isinstance(after, bool) or not isinstance(after, int)):
        raise OpError(f"after: expected a slide number, got {after!r}")
    pos = merge.duplicate(prs, idx, after)
    return f"duplicate S{idx} -> S{pos}"


@op
def op_import(prs, o):
    path = Path(str(req(o, "from")))
    if not path.is_file():
        raise OpError(f"import: {path} not found")
    src = load(path)
    sl = o.get("slides")
    nums = slide_list(src, sl) if isinstance(sl, list) else \
        parse_slide_list(None if sl is None else str(sl), len(src.slides))
    at = o.get("at")
    if at is not None and (isinstance(at, bool) or not isinstance(at, int)):
        raise OpError(f"at: expected a slide number, got {at!r}")
    pos = merge.import_slides(prs, src, nums, at, name=path.name)
    return f"import {path.name} slides {nums} -> S{pos[0]}..S{pos[-1]}"


@op
def op_move(prs, o):
    idx, _, shape = target(prs, o)
    vals = {k: num(o, k) for k in ("x", "y", "w", "h")}
    # read all four first: a placeholder inheriting its xfrm would get zeros for unset values
    box = dict(zip("xywh", (shape.left, shape.top, shape.width, shape.height)))
    box.update({k: emu(v) for k, v in vals.items() if v is not None})
    shape.left, shape.top, shape.width, shape.height = (box[k] for k in "xywh")
    return f"move {label(idx, shape)}: " + ", ".join(f"{k}={v}" for k, v in vals.items()
                                                     if v is not None)


@op
def op_font(prs, o):
    size, color = num(o, "size"), o.get("color")
    if color is not None:
        color = str(color).lstrip("#")
        if not re.fullmatch(r"[0-9A-Fa-f]{6}", color):
            raise OpError(f"color: expected 6 hex digits, got {o['color']!r}")
    if "shape" in o:
        idx, _, shape = target(prs, o)
        scopes, where = [shape._element], label(idx, shape)
    elif "slide" in o:
        idx, slide = resolve_slide(prs, o["slide"])
        scopes, where = [slide._element], f"S{idx}"
    else:
        scopes, where = [s._element for s in prs.slides], "all slides"
    runs = [r for el in scopes for r in el.iter(A + "r")]
    for r in runs:
        font = Font(r.get_or_add_rPr())
        if size is not None:
            font.size = Pt(size)
        if color is not None:
            font.color.rgb = RGBColor.from_string(color.upper())
        if "bold" in o:
            font.bold = bool(o["bold"])
        if "name" in o:
            font.name = str(o["name"])
    return f"font {where}: {len(runs)} run(s)"


def _check_image(path):
    path = Path(str(path))
    if path.suffix.lower() not in IMAGE_EXTS:
        raise OpError(f"image: only png/jpg/gif are supported, not {path.name}")
    if not path.is_file():
        raise OpError(f"image: {path} not found")
    with Image.open(path) as im:
        return path, im.size


def _referenced(element, rid):
    return any(k.startswith(R) and v == rid for el in element.iter() for k, v in el.attrib.items())


def _drop_svg_blips(blip):
    """Remove asvg:svgBlip extensions (the SVG twin of a raster picture); returns their rIds."""
    rids = []
    for svg in list(blip.iter(SVG_BLIP)):
        rids.append(svg.get(R + "embed"))
        ext = svg.getparent()
        lst = ext.getparent()
        lst.remove(ext)
        if len(lst) == 0:
            lst.getparent().remove(lst)
    return [r for r in rids if r]


@op
def op_image(prs, o):
    path, (px_w, px_h) = _check_image(req(o, "path"))
    if "shape" not in o:
        idx, slide = resolve_slide(prs, req(o, "slide"))
        box = req(o, "box")
        if not isinstance(box, list) or len(box) not in (3, 4) or \
                any(isinstance(v, bool) or not isinstance(v, (int, float)) for v in box):
            raise OpError(f"box: expected [x, y, w] (inches), got {box!r}")
        x, y, w = (emu(v) for v in box[:3])
        h = emu(box[3]) if len(box) == 4 else None
        pic = slide.shapes.add_picture(str(path), x, y, width=w, height=h)
        return f"image S{idx}: added {label(idx, pic)} from {path.name}"
    idx, slide, pic = target(prs, o)
    if not isinstance(pic, Picture):
        raise OpError(f"{label(idx, pic)} is not a picture")
    blip = pic._element.blipFill.find(A + "blip")
    old = blip.get(R + "embed")
    if old is None:
        raise OpError(f"{label(idx, pic)} is a linked picture; refusing to replace")
    _, rid = slide.part.get_or_add_image_part(str(path))
    blip.set(R + "embed", rid)
    stale = [old] + _drop_svg_blips(blip)  # the SVG twin would otherwise still be what shows
    for gone in stale:
        if gone != rid and not _referenced(slide.part._element, gone):
            slide.part.rels.pop(gone)  # an unreferenced image part is not saved
    fit = o.get("fit", "contain")
    frame = (pic.left, pic.top, pic.width, pic.height)
    for side in ("left", "right", "top", "bottom"):
        setattr(pic, f"crop_{side}", 0.0)
    img_ar, (fx, fy, fw, fh) = px_w / px_h, frame
    if fit == "contain":
        w, h = (fh * img_ar, fh) if fw / fh > img_ar else (fw, fw / img_ar)
        pic.left, pic.top = int(fx + (fw - w) / 2), int(fy + (fh - h) / 2)
        pic.width, pic.height = int(round(w)), int(round(h))
    elif fit == "fill":
        if img_ar > fw / fh:
            pic.crop_left = pic.crop_right = (1 - (fw / fh) / img_ar) / 2
        else:
            pic.crop_top = pic.crop_bottom = (1 - img_ar / (fw / fh)) / 2
    elif fit != "stretch":
        raise OpError(f"fit: expected contain, fill or stretch, got {fit!r}")
    return f"image {label(idx, pic)}: replaced with {path.name} ({fit})"


@op
def op_pagenums(prs, o):
    rule, start = o.get("rule", "auto"), num(o, "start", 1)
    skip = set(slide_list(prs, o.get("skip") or []))
    bottom, tol = prs.slide_height * 0.8, emu(0.05)

    def candidates(slide):  # top-level text boxes of 1-3 digits in the bottom 20%
        return [sh for sh in slide.shapes
                if sh.has_text_frame and sh.top is not None
                and re.fullmatch(r"\d{1,3}", sh.text_frame.text.strip())
                and sh.top + (sh.height or 0) / 2 >= bottom]

    slides = [(k, s) for k, s in enumerate(prs.slides, 1) if k not in skip]
    cands = {k: candidates(s) for k, s in slides}
    if rule == "auto":
        lefts = sorted({sh.left for c in cands.values() for sh in c})
        if not lefts:
            raise OpError("pagenums: no digit-only box found in the bottom 20% of any slide")
        x = max(lefts, key=lambda v: sum(any(abs(sh.left - v) <= tol for sh in c)
                                         for c in cands.values()))
    elif isinstance(rule, dict):
        x, tol = emu(num(rule, "left_in")), emu(num(rule, "tol_in", 0.05))
    else:
        raise OpError(f"rule: expected auto or {{left_in, tol_in}}, got {rule!r}")
    bad = {k: len(hits) for k, hits in
           ((k, [sh for sh in c if abs(sh.left - x) <= tol]) for k, c in cands.items())
           if len(hits) != 1}
    if bad:
        raise OpError(f"pagenums: slides need exactly one page-number box at x={x / EMU_PER_IN:.2f}"
                      f" in; found {bad} (add them to skip)")
    for k, c in cands.items():
        box = next(sh for sh in c if abs(sh.left - x) <= tol)
        set_paragraphs(box.text_frame, [str(int(start) + k - 1)])  # numbers follow positions
    return f"pagenums: {len(cands)} slide(s) numbered from {start}, skipped {sorted(skip)}"


@op
def op_animate(prs, o):
    from deckkit import animate  # lazy: optional module

    plan = req(o, "plan")
    if isinstance(plan, str):
        plan = yaml.safe_load(Path(plan).read_text(encoding="utf-8"))
    if not isinstance(plan, dict):
        raise OpError("plan: expected a path or a mapping")
    with tempfile.TemporaryDirectory() as d:
        src, out = Path(d, "in.pptx"), Path(d, "out.pptx")
        prs.save(str(src))
        animate.apply_plan(str(src), plan, str(out))
        new = load(out)
    return f"animate: slides {sorted(plan.get('slides') or {})}", new


@op
def op_table_cell(prs, o):
    idx, _, shape = target(prs, o)
    if not getattr(shape, "has_table", False):
        raise OpError(f"{label(idx, shape)} is not a table")
    table, row, col = shape.table, req(o, "row"), req(o, "col")
    if not (isinstance(row, int) and isinstance(col, int)
            and 1 <= row <= len(table.rows) and 1 <= col <= len(table.columns)):
        raise OpError(f"cell ({row},{col}) outside table {len(table.rows)}x{len(table.columns)}")
    set_paragraphs(table.cell(row - 1, col - 1).text_frame, str(req(o, "text")).split("\n"))
    return f"table_cell {label(idx, shape)} r{row}c{col}"


@op
def op_add_slide(prs, o):
    ref = req(o, "layout")
    layouts = [lo for m in prs.slide_masters for lo in m.slide_layouts]
    if isinstance(ref, int) and not isinstance(ref, bool):
        if not 1 <= ref <= len(layouts):
            raise OpError(f"layout {ref} out of range 1..{len(layouts)}")
        layout = layouts[ref - 1]
    else:
        hits = [lo for lo in layouts if lo.name == str(ref)]
        if not hits:
            raise OpError(f"no layout named {ref!r}; have {[lo.name for lo in layouts]}")
        layout = hits[0]
    count = len(prs.slides)
    after = o.get("after", count)
    if isinstance(after, bool) or not isinstance(after, int) or not 0 <= after <= count:
        raise OpError(f"after: expected 0..{count}, got {after!r}")
    slide = prs.slides.add_slide(layout)
    if "title" in o:
        if slide.shapes.title is None:
            raise OpError(f"layout {layout.name!r} has no title placeholder")
        slide.shapes.title.text = str(o["title"])
    sld_id = sld_ids(prs)[-1]
    sld_ids(prs).remove(sld_id)
    sld_ids(prs).insert(after, sld_id)
    merge.sync_sections(prs)
    return f"add_slide S{after + 1} layout {layout.name!r}"


@op
def op_zorder(prs, o):
    idx, _, shape = target(prs, o)
    to, el = req(o, "to"), shape._element
    tree = el.getparent()
    if to == "front":
        tree.remove(el)
        ext = tree.find(P + "extLst")
        ext.addprevious(el) if ext is not None else tree.append(el)
    elif to == "back":
        tree.remove(el)
        tree.insert(2, el)  # after p:nvGrpSpPr and p:grpSpPr
    else:
        raise OpError(f"to: expected front or back, got {to!r}")
    return f"zorder {label(idx, shape)} -> {to}"


def _cnvpr(shape):
    return shape._element._nvXxPr.cNvPr


@op
def op_remove_shape(prs, o):
    idx, slide = resolve_slide(prs, req(o, "slide"))
    refs = o["shape"] if isinstance(o.get("shape"), list) else [req(o, "shape")]
    shapes = [resolve_shape(slide, r) for r in refs]
    timing = slide._element.find(P + "timing")
    done = []
    for shape in shapes:
        spid = str(shape.shape_id)
        if timing is not None and any(el.get("spid") == spid for el in timing.iter()):
            raise OpError(f"remove_shape: {label(idx, shape)} is animated; remove its animation first")
        el = shape._element
        rids = {v for e in el.iter() for k, v in e.attrib.items() if k.startswith(R)}
        el.getparent().remove(el)
        for rid in rids:  # drop picture/media rels nothing else on the slide uses
            if not _referenced(slide._element, rid):
                slide.part.drop_rel(rid)
        done.append(label(idx, shape))
    return "remove_shape " + ", ".join(done)


@op
def op_rename(prs, o):
    idx, _, shape = target(prs, o)
    old = shape.name
    _cnvpr(shape).set("name", str(req(o, "name")))
    return f"rename S{idx} #{shape.shape_id} {old!r} -> {shape.name!r}"


@op
def op_alt_text(prs, o):
    idx, _, shape = target(prs, o)
    _cnvpr(shape).set("descr", str(req(o, "text")))
    return f"alt_text {label(idx, shape)}"


# -- driver ----------------------------------------------------------------------------------------

def run_ops(prs, ops):
    lines = []
    for i, o in enumerate(ops, 1):
        name = o.get("op") if isinstance(o, dict) else None
        try:
            if name not in OPS:
                raise OpError(f"unknown op {name!r}; known: {', '.join(sorted(OPS))}")
            res = OPS[name](prs, o)
        except DeckError:  # unreadable input deck (import source): keep its exit code
            raise
        except SystemExit as e:  # util helpers raise SystemExit(message)
            raise OpError(f"op {i} ({name}): {e.code}") from None
        except Exception as e:
            raise OpError(f"op {i} ({name}): {e}") from e
        if isinstance(res, tuple):
            res, prs = res
        lines.append(f"{i} {res}")
    return prs, lines


def save_atomic(prs, out, src=None):
    """Temp file next to -o, reopened, zip-checked and `deck check`ed (findings the input src did
    not have refuse the save), then renamed over -o."""
    # slideN.xml in deck order (python-pptx only renames when .slides is read)
    prs.part.rename_slide_parts([sld_id.rId for sld_id in sld_ids(prs)])
    out.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp = tempfile.mkstemp(prefix=f".{out.stem}.", suffix=".tmp.pptx", dir=out.parent)
    try:
        with os.fdopen(fd, "wb") as f:
            prs.save(f)
        try:
            Presentation(tmp)
        except Exception as e:  # noqa: BLE001 - lxml/python-pptx raise many types on a broken save
            what = str(e).splitlines()[0] if str(e) else ""
            raise OpError(f"the written package cannot be reopened ({type(e).__name__}: {what}); "
                          f"nothing saved") from None
        with zipfile.ZipFile(tmp) as z:
            bad = z.testzip()
        if bad:
            raise OpError(f"written package has a corrupt member {bad}")
        check.guard(tmp, src)
        os.replace(tmp, out)
    except BaseException:
        if os.path.exists(tmp):
            os.unlink(tmp)
        raise


def _same_file(a, b):
    if a.resolve() == b.resolve():
        return True
    return b.exists() and os.path.samefile(a, b)


def main(argv):
    ap = argparse.ArgumentParser(prog="deck apply", description=__doc__.splitlines()[0])
    ap.add_argument("input")
    ap.add_argument("spec")
    ap.add_argument("-o", "--output", required=True)
    ap.add_argument("--dry-run", action="store_true", help="print one line per op, write nothing")
    a = ap.parse_args(argv)
    src, out = Path(a.input), Path(a.output)
    if not src.is_file():
        print(f"apply: {src} not found", file=sys.stderr)
        return 2
    if _same_file(src, out):
        print("apply: -o must differ from the input file", file=sys.stderr)
        return 2
    try:
        spec = load_yaml(a.spec, "spec")
        ops = spec.get("ops") if isinstance(spec, dict) else None
        if not isinstance(ops, list):
            raise OpError("spec must be a mapping with an 'ops' list")
        prs, lines = run_ops(load(src), ops)
        if a.dry_run:
            print("\n".join(lines))
            return 0
        save_atomic(prs, out, src)
    except (OpError, OSError, yaml.YAMLError, ValueError) as e:
        print(f"apply: {e}", file=sys.stderr)
        return 1
    print("\n".join(lines), file=sys.stderr)
    print(out)
    return 0
