"""deck extract: pptx -> compact Markdown (+ optional JSON). See DESIGN.md § extract."""
import argparse
import json
import os
import sys
from collections import Counter
from pathlib import Path

from lxml import etree

from deckkit.util import NS, emu_to_in, load, parse_slide_list

BR = "\\n"  # a soft line break inside one paragraph


def _num(v):
    """Inches, 2 decimals, no trailing zeros ('-0' folded to '0')."""
    return format(round(v, 2) + 0.0, "g")


def _geom(sh):
    x, y, w, h = (emu_to_in(v) for v in (sh.left, sh.top, sh.width, sh.height))
    return x, y, w, h


def _clean(text):
    return text.replace("\v", BR).replace("\r", "").replace("\n", BR)


# --------------------------------------------------------------------------- font size

def _lvl_size(lst_style, level):
    """sz (pt) of a:lvlNpPr/a:defRPr inside an a:lstStyle-like element, or None."""
    if lst_style is None:
        return None
    ppr = lst_style.find(f"a:lvl{level + 1}pPr", NS)
    d = ppr.find("a:defRPr", NS) if ppr is not None else None
    if d is not None and d.get("sz"):
        return int(d.get("sz")) / 100
    return None


def _ph_lst_style(ph_shape):
    return ph_shape._element.find("p:txBody/a:lstStyle", NS)


def _inherited_size(prs, slide, shape, level):
    """Size from the shape's lstStyle, layout/master placeholder, master txStyles, presentation default."""
    own = _lvl_size(shape._element.find("p:txBody/a:lstStyle", NS), level)
    if own:
        return own
    master = slide.slide_layout.slide_master
    style_name = "otherStyle"
    if shape.is_placeholder:
        ph = shape.placeholder_format
        ph_type = ph.type
        tname = str(ph_type).split(".")[-1].split(" ")[0] if ph_type is not None else "OBJECT"
        if tname in ("TITLE", "CENTER_TITLE", "VERTICAL_TITLE"):
            style_name = "titleStyle"
        elif tname in ("BODY", "OBJECT", "SUBTITLE", "VERTICAL_BODY", "VERTICAL_OBJECT", "CHART",
                       "TABLE", "PICTURE", "BITMAP", "MEDIA_CLIP", "ORG_CHART"):
            style_name = "bodyStyle"
        for container in (slide.slide_layout, master):
            for cand in container.placeholders:
                same = cand.placeholder_format.idx == ph.idx or (
                    container is master and cand.placeholder_format.type == ph_type)
                if same:
                    sz = _lvl_size(_ph_lst_style(cand), level)
                    if sz:
                        return sz
                    break
        sz = _lvl_size(master._element.find(f"p:txStyles/p:{style_name}", NS), level)
        if sz:
            return sz
    else:
        sz = _lvl_size(master._element.find("p:txStyles/p:otherStyle", NS), level)
        if sz:
            return sz
    return _lvl_size(prs.part._element.find("p:defaultTextStyle", NS), level)


def _dominant_size(prs, slide, shape, paragraphs_xml):
    """Font size (pt) covering the most characters; None when nothing resolves."""
    weight = Counter()
    for p in paragraphs_xml:
        ppr = p.find("a:pPr", NS)
        level = int(ppr.get("lvl", "0")) if ppr is not None else 0
        inherited = "unset"
        for r in p.findall("a:r", NS):
            n = len(r.findtext("a:t", default="", namespaces=NS))
            if not n:
                continue
            rpr = r.find("a:rPr", NS)
            if rpr is not None and rpr.get("sz"):
                size = int(rpr.get("sz")) / 100
            else:
                if inherited == "unset":
                    inherited = _inherited_size(prs, slide, shape, level)
                size = inherited
            if size:
                weight[size] += n
    return weight.most_common(1)[0][0] if weight else None


# --------------------------------------------------------------------------- shapes

def _kind(sh):
    el = sh._element
    tag = etree.QName(el).localname
    if tag == "grpSp":
        return "group"
    if tag == "pic":
        return "media" if el.xpath(".//a:videoFile|.//a:audioFile") else "picture"
    if tag == "graphicFrame":
        uri = (el.xpath(".//a:graphicData/@uri") or [""])[0]
        if uri.endswith("/table"):
            return "table"
        if uri.endswith("/chart"):
            return "chart"
        if "diagram" in uri:
            return "smartart"
        if "ole" in uri.lower() or el.xpath(".//p:oleObj"):
            return "ole"
        return "graphic"
    if tag == "cxnSp":
        return "line"
    if tag == "sp":
        return "text" if sh.has_text_frame else "shape"
    return "shape"


def _picture_ref(sh):
    blip = sh._element.find(".//a:blip", NS)
    if blip is None:
        return ""
    rid = blip.get(f"{{{NS['r']}}}embed")
    if not rid:
        return "(linked)"
    try:
        name = str(sh.part.related_part(rid).partname)
    except KeyError:
        return ""
    return name[len("/ppt/"):] if name.startswith("/ppt/") else name.lstrip("/")


def _alt(sh):
    for c in sh._element.xpath("./*[1]/p:cNvPr"):
        return _clean(c.get("descr") or "")[:60]
    return ""


def _chart_type(sh):
    try:
        return sh.chart.chart_type.name.lower()
    except Exception:
        return "?"


def _table_rows(sh):
    rows = []
    for row in sh.table.rows:
        cells = []
        for cell in row.cells:
            txt = "" if cell.is_spanned else _clean(cell.text_frame.text)
            cells.append(txt.replace("|", "\\|").strip())
        rows.append(cells)
    return rows


def _build_shape(prs, slide, sh):
    kind = _kind(sh)
    x, y, w, h = _geom(sh)
    d = {"id": sh.shape_id, "name": " ".join(sh.name.split("\n")), "kind": kind,
         "x": x, "y": y, "w": w, "h": h, "font_pt": None, "text": "", "paragraphs": [],
         "children": None}
    try:
        rot = sh.rotation
    except (AttributeError, ValueError):
        rot = 0
    if rot:
        d["rotation"] = round(rot, 1)
    if kind == "group":
        d["children"] = [_build_shape(prs, slide, c) for c in sh.shapes]
    elif kind == "picture" or kind == "media":
        d["src"] = _picture_ref(sh)
        alt = _alt(sh)
        if alt:
            d["alt"] = alt
    elif kind == "chart":
        d["chart_type"] = _chart_type(sh)
    elif kind == "table":
        rows = _table_rows(sh)
        d["rows"] = rows
        d["table"] = [len(rows), len(rows[0]) if rows else 0]
        d["text"] = "\n".join("| " + " | ".join(r) + " |" for r in rows)
    elif kind == "text":
        paras = [{"text": _clean(p.text), "level": p.level} for p in sh.text_frame.paragraphs]
        d["paragraphs"] = paras
        d["text"] = "\n".join(p["text"] for p in paras)
        if not any(p["text"].strip() for p in paras):
            d["empty"] = True
        else:
            d["font_pt"] = _dominant_size(prs, slide, sh,
                                          sh.text_frame._txBody.findall("a:p", NS))
        cnv = sh._element.find("p:nvSpPr/p:cNvSpPr", NS)
        is_textbox = cnv is not None and cnv.get("txBox") == "1"
        if d.get("empty") and not sh.is_placeholder and not is_textbox:
            d["kind"] = "shape"  # empty decorative autoshape: not a text slot
            d.pop("empty")
    return d


def _pt(v):
    return "?" if v is None else f"{v:g}pt"


def _shape_md(d, depth):
    pad = "  " * depth
    head = f'{pad}#{d["id"]} "{d["name"]}"'
    kind = d["kind"]
    geo = f'({_num(d["x"])},{_num(d["y"])} {_num(d["w"])}x{_num(d["h"])})'
    if "rotation" in d:
        geo += f' rot={d["rotation"]:g}'
    if kind == "group":
        out = [f"{head} group {geo}"]
        for c in d["children"]:
            out += _shape_md(c, depth + 1)
        return out
    if kind in ("picture", "media"):
        line = f"{head} {kind} {geo} {d.get('src', '')}".rstrip()
        if d.get("alt"):
            line += f' alt="{d["alt"]}"'
        return [line]
    if kind == "chart":
        return [f'{head} chart ({d["chart_type"]}) {geo}']
    if kind == "table":
        rows, cols = d["table"]
        return [f"{head} table {rows}x{cols} {geo}:"] + [f"{pad}  {ln}" for ln in d["text"].splitlines()]
    if kind == "text":
        if d.get("empty"):
            return [f"{head} {geo}: (empty)"]
        paras = [p for p in d["paragraphs"] if p["text"].strip()]
        prefix = f"{head} {geo} {_pt(d['font_pt'])}:"
        if len(paras) == 1:
            return [f"{prefix} {paras[0]['text'].strip()}"]
        return [prefix] + [f"{pad}  {'  ' * p['level']}- {p['text'].strip()}" for p in paras]
    return [f"{head} {kind} {geo}"]


# --------------------------------------------------------------------------- slides

def _slide_title(slide):
    t = slide.shapes.title
    if t is not None and t.has_text_frame:
        return _clean(t.text_frame.text).strip()
    return ""


def _anim_steps(slide):
    """Build order: [[(class, spid), ...] per click step]; step 0 runs with the slide."""
    P = "{%s}" % NS["p"]
    timing = slide._element.find(P + "timing")
    if timing is None:
        return []
    steps = [[]]
    for ctn in timing.iter(P + "cTn"):
        cls = ctn.get("presetClass")
        if not cls:
            continue
        if ctn.get("nodeType") == "clickEffect":
            steps.append([])
        tgt = ctn.find(f".//{P}spTgt")
        steps[-1].append((cls, tgt.get("spid") if tgt is not None else "?"))
    return steps if any(steps) else []


def _anim_md(steps):
    word = {"entr": "in", "exit": "out", "emph": "emph", "path": "path"}
    parts = []
    for i, step in enumerate(steps):
        if not step:
            continue
        by = {}
        for cls, spid in step:
            by.setdefault(word.get(cls, cls), []).append(f"#{spid}")
        parts.append(("[load] " if i == 0 else f"[click {i}] ") +
                     ", ".join(f"{k} {' '.join(v)}" for k, v in by.items()))
    return "anim: " + " · ".join(parts) + "  (static render overlays all steps)"


def _build_slide(prs, slide, n, notes):
    d = {"n": n, "layout": slide.slide_layout.name, "title": _slide_title(slide),
         "hidden": slide._element.get("show") == "0",
         "shapes": [_build_shape(prs, slide, sh) for sh in slide.shapes]}
    steps = _anim_steps(slide)
    if steps:
        d["anim"] = [[{"class": c, "shape_id": sp} for c, sp in st] for st in steps]
    if notes and slide.has_notes_slide:
        tf = slide.notes_slide.notes_text_frame
        if tf is not None and tf.text.strip():
            d["notes"] = tf.text.strip()
    return d


def _slide_md(d, size):
    head = f'## S{d["n"]} · layout "{d["layout"]}" · {size}'
    if d["hidden"]:
        head += " · hidden"
    lines = [head]
    if d["title"]:
        lines.append(f"title: {d['title']}")
    for sh in d["shapes"]:
        lines += _shape_md(sh, 0)
    if d.get("anim"):
        lines.append(_anim_md([[(e["class"], e["shape_id"]) for e in st] for st in d["anim"]]))
    if d.get("notes"):
        note = d["notes"].replace("\r", "").splitlines()
        lines.append("notes: " + note[0])
        lines += [f"  {ln}" for ln in note[1:]]
    return "\n".join(lines)


def build(prs, slide_numbers, notes=True):
    slides = list(prs.slides)
    return {
        "slide_w_in": emu_to_in(prs.slide_width),
        "slide_h_in": emu_to_in(prs.slide_height),
        "slides": [_build_slide(prs, slides[n - 1], n, notes) for n in slide_numbers],
    }


def to_markdown(data):
    size = f'{_num(data["slide_w_in"])}x{_num(data["slide_h_in"])}in'
    return "\n\n".join(_slide_md(s, size) for s in data["slides"]) + "\n"


# --------------------------------------------------------------------------- cli

def _same_file(a, b):
    a, b = Path(a), Path(b)
    if a.resolve() == b.resolve():
        return True
    try:
        return a.exists() and b.exists() and os.path.samefile(a, b)
    except OSError:
        return False


def _write(path, text):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    with open(path, "w", encoding="utf-8", newline="\n") as f:
        f.write(text)


def main(argv):
    ap = argparse.ArgumentParser(prog="deck extract",
                                 description="Compact Markdown (and JSON) view of a deck.")
    ap.add_argument("input", help="input .pptx (never modified)")
    ap.add_argument("-o", "--out", help="Markdown output path (default: stdout)")
    ap.add_argument("--json", dest="json_out", help="also write the same data as JSON here")
    ap.add_argument("--slides", help='only these slides, e.g. "3,5-7"')
    ap.add_argument("--no-notes", action="store_true", help="omit speaker notes")
    args = ap.parse_args(argv)

    if not Path(args.input).is_file():
        ap.error(f"input not found: {args.input}")
    outs = [p for p in (args.out, args.json_out) if p]
    for p in outs:
        if _same_file(args.input, p):
            ap.error(f"refusing to write {p}: it is the input file")
    if args.out and args.json_out and _same_file(args.out, args.json_out):
        ap.error("-o and --json point to the same file")

    try:
        prs = load(args.input)
    except Exception as e:
        print(f"deck extract: cannot open {args.input}: {e}", file=sys.stderr)
        return 1
    try:
        numbers = parse_slide_list(args.slides, len(prs.slides))
    except (SystemExit, ValueError) as e:
        ap.error(str(e.code) if isinstance(e, SystemExit) else f"bad --slides: {args.slides!r}")
    numbers = list(dict.fromkeys(numbers))

    data = build(prs, numbers, notes=not args.no_notes)
    md = to_markdown(data)
    if args.out:
        _write(args.out, md)
        print(args.out)
    else:
        sys.stdout.write(md)
    if args.json_out:
        _write(args.json_out, json.dumps(data, ensure_ascii=False, indent=1) + "\n")
        print(args.json_out, file=sys.stdout if args.out else sys.stderr)
    print(f"extracted {len(numbers)} slide(s), {len(md.encode('utf-8'))} bytes", file=sys.stderr)
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
