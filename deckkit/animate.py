"""deck animate IN.pptx PLAN.yaml -o OUT.pptx

Injects native slide transitions and entrance builds from a YAML plan. Generalised from
W43/anim/add_animations.py (PowerPoint opened its output without repair). Only the
`ppt/slides/slideN.xml` members of planned slides change; every other zip member is copied with
identical bytes, order and compress_type.

Plan:
  defaults: {transition: fade, dur: 0.7, build: fade, gap_ms: 100, build_dur: 0.4}
  slides:
    2: {transition: push, dur: 0.8, builds: [{shapes: [5, 6], effect: wipe, dir: left}]}
    4: {builds: [{shapes: [9]}, {shapes: [10, 11], effect: appear}]}

  transition  fade|push|wipe|cover|uncover|cut|morph|none (none removes the transition);
              morph = PowerPoint Morph by object (fade Fallback); shapes that should glide
              between two slides need the same name on both, best "!!name"
  click       per build: true = this build (and the ones after it) waits for a click
  dur         transition duration in seconds; transition_dir l|r|u|d (default l)
  build       default entrance effect: fade|wipe|appear;  build_dur seconds (per build: dur)
  builds      each build = one chunk; its first shape is After Previous, the rest With Previous,
              chunks follow one another automatically (gap_ms pause before each effect)
  shapes      top-level shape ids (or exact names) of that slide
A planned slide with neither its own nor a default `transition` keeps its existing p:transition.
A slide without a `builds` key keeps its existing p:timing; `builds: []` removes it.
"""
import argparse
import copy
import os
import sys
import zipfile
from pathlib import Path

import yaml
from lxml import etree

from deckkit import check, util

NS = util.NS
P = "{%s}" % NS["p"]
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"
SHAPE_TAGS = ("sp", "pic", "graphicFrame", "grpSp", "cxnSp")
CHILD_ORDER = ["cSld", "clrMapOvr", "transition", "timing", "extLst"]

TRANSITIONS = {  # name -> element xml for a given dir letter
    "fade": lambda d: "<p:fade/>",
    "push": lambda d: '<p:push dir="%s"/>' % d,
    "wipe": lambda d: '<p:wipe dir="%s"/>' % d,
    "cover": lambda d: '<p:cover dir="%s"/>' % d,
    "uncover": lambda d: '<p:pull dir="%s"/>' % d,
    "cut": lambda d: "<p:cut/>",
}
WIPE_DIRS = {"up": (1, "wipe(up)"), "right": (2, "wipe(right)"),
             "down": (4, "wipe(down)"), "left": (8, "wipe(left)")}


def fail(msg):
    raise SystemExit(msg)


def _local(el):
    return etree.QName(el).localname


# --------------------------------------------------------------------------
# transitions
# --------------------------------------------------------------------------
def _seconds(v, what):
    """A finite, non-negative duration in seconds (NaN/inf would write an invalid package)."""
    try:
        sec = float(v)
    except (TypeError, ValueError):
        sec = float("nan")
    if not 0 <= sec < 86400:  # false for NaN too
        fail(f"{what}: expected seconds between 0 and 86400, got {v!r}")
    return sec


P159 = "http://schemas.microsoft.com/office/powerpoint/2015/09/main"


def morph_element(ms):
    """Morph needs p159 (PowerPoint 2019+); wrapped like PowerPoint writes it, fade Fallback."""
    spd = "slow" if ms >= 750 else "med" if ms >= 500 else "fast"
    xml = ('<mc:AlternateContent xmlns:mc="%s"><mc:Choice xmlns:p159="%s" xmlns:p14="%s" '
           'xmlns:p="%s" Requires="p159"><p:transition spd="%s" p14:dur="%d">'
           '<p159:morph option="byObject"/></p:transition></mc:Choice><mc:Fallback>'
           '<p:transition xmlns:p="%s" spd="%s"><p:fade/></p:transition></mc:Fallback>'
           '</mc:AlternateContent>' % (MC, P159, P14, NS["p"], spd, ms, NS["p"], spd))
    return etree.fromstring(xml)


def transition_element(name, dur, dirl):
    if name == "morph":
        return morph_element(int(round(_seconds(dur, "dur") * 1000)))
    if name not in TRANSITIONS:
        fail(f"unknown transition {name!r}; use one of {sorted(TRANSITIONS) + ['morph']} or 'none'")
    if dirl not in ("l", "r", "u", "d"):
        fail(f"bad transition_dir {dirl!r}; use l, r, u or d")
    ms = int(round(_seconds(dur, 'dur') * 1000))
    spd = "slow" if ms >= 750 else "med" if ms >= 500 else "fast"
    inner = TRANSITIONS[name](dirl)
    # plain p:transition (valid at every p:sld child position); p14:dur is declared Ignorable
    # locally so consumers that predate PowerPoint 2010 skip the exact duration
    xml = ('<p:transition xmlns:p="%s" xmlns:mc="%s" xmlns:p14="%s" mc:Ignorable="p14" '
           'spd="%s" p14:dur="%d">%s</p:transition>' % (NS["p"], MC, P14, spd, ms, inner))
    return etree.fromstring(xml)


# --------------------------------------------------------------------------
# shapes and timing
# --------------------------------------------------------------------------
class Shp:
    def __init__(self, el):
        self.tag = _local(el)
        cnv = el.find(".//p:cNvPr", NS)
        self.id, self.name = int(cnv.get("id")), cnv.get("name")
        self.kind = self.tag
        if self.tag == "graphicFrame":
            uri = el.find(".//a:graphicData", NS).get("uri", "")
            self.kind = "chart" if uri.endswith("/chart") else "table"


def top_level_shapes(root):
    tree = root.find("p:cSld/p:spTree", NS)
    return [Shp(el) for el in tree if _local(el) in SHAPE_TAGS]


def resolve_ref(ref, shapes, n):
    if isinstance(ref, bool) or not isinstance(ref, (int, str)):
        fail(f"slide {n}: bad shape reference {ref!r}")
    if isinstance(ref, int):
        hits = [s for s in shapes if s.id == ref]
    else:
        hits = [s for s in shapes if s.name == ref]
    if len(hits) != 1:
        fail(f"slide {n}: shape {ref!r} matched {len(hits)} top-level shapes")
    return hits[0]


class Ids:
    def __init__(self):
        self.n = 2  # 1 = root, 2 = mainSeq

    def next(self):
        self.n += 1
        return self.n


def effect_xml(ids, shp, node_type, delay, dur_ms, effect, wdir):
    grp = ' grpId="0"' if shp.kind in ("sp", "chart") else ""
    a, b = ids.next(), ids.next()
    if effect == "appear":
        pid, sub, anim = 1, 0, ""
    else:
        pid, sub, filt = (22,) + WIPE_DIRS[wdir] if effect == "wipe" else (10, 0, "fade")
        anim = ('<p:animEffect transition="in" filter="%s"><p:cBhvr><p:cTn id="%d" dur="%d"/>'
                '<p:tgtEl><p:spTgt spid="%d"/></p:tgtEl></p:cBhvr></p:animEffect>'
                % (filt, ids.next(), dur_ms, shp.id))
    return (
        '<p:par><p:cTn id="%d" presetID="%d" presetClass="entr" presetSubtype="%d" fill="hold"%s '
        'nodeType="%s"><p:stCondLst><p:cond delay="%d"/></p:stCondLst><p:childTnLst>'
        '<p:set><p:cBhvr><p:cTn id="%d" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/>'
        "</p:stCondLst></p:cTn>"
        '<p:tgtEl><p:spTgt spid="%d"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility'
        '</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set>'
        "%s</p:childTnLst></p:cTn></p:par>"
    ) % (a, pid, sub, grp, node_type, delay, b, shp.id, anim)


def timing_element(chunks):
    """chunks: list of (opts dict, [Shp]). Returns a p:timing element."""
    ids = Ids()
    groups, inner_xml, bld, seen = [], [], [], set()
    start = 0
    for opts, shapes in chunks:
        if opts.get("click") and inner_xml:  # a click build opens a new click group
            groups.append(inner_xml)
            inner_xml, start = [], 0
        inner_id = ids.next()
        effs, end = [], 0
        dur_ms = int(round(opts["dur"] * 1000))
        for k, s in enumerate(shapes):
            first = ("clickEffect" if opts.get("click") and not inner_xml else "afterEffect")
            effs.append(effect_xml(ids, s, first if k == 0 else "withEffect",
                                   opts["gap_ms"], dur_ms, opts["effect"], opts["dir"]))
            end = max(end, opts["gap_ms"] + (0 if opts["effect"] == "appear" else dur_ms))
            if s.id in seen:
                continue
            seen.add(s.id)
            if s.tag == "sp":
                bld.append('<p:bldP spid="%d" grpId="0" animBg="1"/>' % s.id)
            elif s.kind == "chart":
                bld.append('<p:bldGraphic spid="%d" grpId="0"><p:bldAsOne/></p:bldGraphic>' % s.id)
        inner_xml.append(
            '<p:par><p:cTn id="%d" fill="hold"><p:stCondLst><p:cond delay="%d"/></p:stCondLst>'
            "<p:childTnLst>%s</p:childTnLst></p:cTn></p:par>" % (inner_id, start, "".join(effs)))
        start += end
    groups.append(inner_xml)
    auto = not chunks[0][0].get("click")
    outer_xml = []
    for gi, g in enumerate(groups):  # group 0 starts after the transition unless it is a click
        cond = ('<p:cond delay="indefinite"/><p:cond evt="onBegin" delay="0"><p:tn val="2"/>'
                '</p:cond>' if gi == 0 and auto else '<p:cond delay="indefinite"/>')
        outer_xml.append('<p:par><p:cTn id="%d" fill="hold"><p:stCondLst>%s</p:stCondLst>'
                         '<p:childTnLst>%s</p:childTnLst></p:cTn></p:par>'
                         % (ids.next(), cond, "".join(g)))
    xml = (
        '<p:timing xmlns:p="%s"><p:tnLst><p:par>'
        '<p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>'
        '<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq">'
        '<p:childTnLst>%s'
        "</p:childTnLst></p:cTn>"
        '<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond>'
        "</p:prevCondLst>"
        '<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond>'
        "</p:nextCondLst></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst>%s</p:timing>"
    ) % (NS["p"], "".join(outer_xml),
         "<p:bldLst>%s</p:bldLst>" % "".join(bld) if bld else "")
    return etree.fromstring(xml)


# --------------------------------------------------------------------------
# slide rewriting
# --------------------------------------------------------------------------
def _is_transition(el):
    if _local(el) == "transition":
        return True
    # PowerPoint-written decks wrap the transition in mc:AlternateContent
    return _local(el) == "AlternateContent" and el.find(".//p:transition", NS) is not None


def _place(root, el, slot):
    """Insert el as the p:sld child for `slot` ('transition' | 'timing') in schema order."""
    later = CHILD_ORDER[CHILD_ORDER.index(slot) + 1:]
    for ch in root:
        if isinstance(ch.tag, str) and ch.tag.startswith(P) and _local(ch) in later:
            ch.addprevious(el)
            return
    root.append(el)


def rewrite_slide(raw, n, spec, defaults):
    """Return the new bytes of one slide part, or None when the spec changes nothing."""
    try:
        root = etree.fromstring(raw, etree.XMLParser(resolve_entities=False, no_network=True))
    except etree.XMLSyntaxError as e:
        fail(f"slide {n}: not well-formed XML ({e})")
    if root.getroottree().docinfo.doctype or next(root.iter(etree.Entity), None) is not None:
        fail(f"slide {n}: declares a DOCTYPE / uses entity references (not allowed in OOXML parts)")
    changed = False

    tname = spec.get("transition", defaults.get("transition"))
    if tname is not None:
        for ch in [c for c in root if isinstance(c.tag, str) and _is_transition(c)]:
            root.remove(ch)
        if str(tname).lower() != "none":
            dur = spec.get("dur", defaults.get("dur", 0.7))
            dirl = spec.get("transition_dir", defaults.get("transition_dir", "l"))
            _place(root, transition_element(str(tname).lower(), dur, dirl), "transition")
        changed = True

    if "builds" in spec:
        for ch in root.findall("p:timing", NS):
            root.remove(ch)
        builds = spec["builds"] or []
        if builds:
            shapes = top_level_shapes(root)
            used, chunks = set(), []
            for bi, b in enumerate(builds, 1):
                if not isinstance(b, dict) or not b.get("shapes"):
                    fail(f"slide {n}: build {bi} needs a non-empty `shapes` list")
                effect = str(b.get("effect", spec.get("build", defaults.get("build", "fade"))))
                if effect not in ("fade", "wipe", "appear"):
                    fail(f"slide {n}: unknown effect {effect!r}; use fade, wipe or appear")
                wdir = str(b.get("dir", "left"))
                if effect == "wipe" and wdir not in WIPE_DIRS:
                    fail(f"slide {n}: bad wipe dir {wdir!r}; use left, right, up or down")
                click = b.get("click", False)
                if not isinstance(click, bool):
                    fail(f"slide {n}: build {bi}: `click` must be true or false, got {click!r}")
                got = []
                for ref in b["shapes"]:
                    s = resolve_ref(ref, shapes, n)
                    if s.id in used:
                        fail(f"slide {n}: shape {ref!r} appears in more than one build")
                    used.add(s.id)
                    got.append(s)
                chunks.append(({
                    "effect": effect, "dir": wdir, "click": click,
                    "dur": _seconds(b.get("dur", spec.get("build_dur", defaults.get("build_dur", 0.4))),
                                    "build dur"),
                    "gap_ms": int(b.get("gap_ms", spec.get("gap_ms", defaults.get("gap_ms", 100)))),
                }, got))
            _place(root, timing_element(chunks), "timing")
        changed = True

    if not changed:
        return None
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def apply_plan(path_in, plan, path_out):
    """Write path_out = path_in + the animations in `plan` (a dict). Raises SystemExit(msg) on a
    bad plan; nothing is written then. path_in is never modified."""
    path_in, path_out = Path(path_in), Path(path_out)
    if path_in.resolve() == path_out.resolve():
        fail("refusing to write the output over the input")
    if not isinstance(plan, dict) or not isinstance(plan.get("slides"), dict):
        fail("plan needs a `slides:` mapping of slide number -> spec")
    defaults = plan.get("defaults") or {}
    prs = util.load(path_in)
    parts = {i: s.part.partname.lstrip("/") for i, s in enumerate(prs.slides, 1)}

    new_parts = {}
    with zipfile.ZipFile(path_in) as zin:
        for key, spec in plan["slides"].items():
            try:
                n = int(key)
            except (TypeError, ValueError):
                fail(f"bad slide key {key!r} in plan (use the slide number)")
            if n not in parts:
                fail(f"plan names slide {n}, the deck has {len(parts)} slides")
            data = rewrite_slide(zin.read(parts[n]), n, spec or {}, defaults)
            if data is not None:
                new_parts[parts[n]] = data

        check.refuse_duplicate_members(zin.namelist())  # zipfile would warn on stderr when writing
        path_out.parent.mkdir(parents=True, exist_ok=True)
        tmp = path_out.with_name(path_out.name + ".tmp")
        try:
            with zipfile.ZipFile(tmp, "w") as zout:
                for info in zin.infolist():
                    data = new_parts.get(info.filename)
                    if data is None:
                        data = zin.read(info.filename)
                    zi = copy.copy(info)
                    zout.writestr(zi, data, compress_type=info.compress_type)
            check.guard(tmp, path_in)
            os.replace(tmp, path_out)
        except BaseException:
            tmp.unlink(missing_ok=True)
            raise
    return sorted(new_parts)


def main(argv=None):
    ap = argparse.ArgumentParser(prog="deck animate", description=__doc__.split("\n\n")[0])
    ap.add_argument("input", help="source pptx (never modified)")
    ap.add_argument("plan", help="plan YAML (see module docstring)")
    ap.add_argument("-o", "--output", required=True, help="output pptx")
    a = ap.parse_args(argv)
    src, out = Path(a.input), Path(a.output)
    if src.resolve() == out.resolve():
        print("refusing to write the output over the input", file=sys.stderr)
        return 2
    for p in (src, Path(a.plan)):
        if not p.is_file():
            print(f"not found: {p}", file=sys.stderr)
            return 2
    plan = util.load_yaml(a.plan, "plan")
    try:
        changed = apply_plan(src, plan, out)
    except SystemExit as e:
        if e.code in (None, 0) or isinstance(e.code, int):
            raise
        print(e.code, file=sys.stderr)
        return 1
    except OSError as e:  # unwritable -o, disk full, ...: nothing is left behind (tmp is unlinked)
        print(f"animate: cannot write {out}: {e.strerror or e}", file=sys.stderr)
        return 1
    print(out)
    print(f"animated {len(changed)} slide part(s)", file=sys.stderr)
    return 0


if __name__ == "__main__":
    sys.exit(main())
