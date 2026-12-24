"""deck check PPTX [--json] [--xsd] [--baseline IN.pptx] — package validator (HARDEN H17, H18).

Library use (also by every writer before it saves, and by render before PowerPoint opens a deck):

    check_package(src, xsd=False) -> [{"code", "part", "msg"}, ...]
        src: path, bytes or an open zipfile.ZipFile. Pure: reads the zip, writes nothing.
        Structural checks (H17), no schema; xsd=True adds the ECMA-376 schema errors (H18, code "xsd").
    new_findings(findings, baseline) -> findings not already in baseline (same code + msg;
        the part name is ignored because slide parts get renumbered by a save)
    refuse_duplicate_members(names) -> raises util.DeckError(exit 1) before a writer that copies
        zip members writes the first one
    guard(out, src=None) -> raises util.DeckError(exit 1) when `out` (the file about to be saved)
        has a finding that `src` (the input deck) did not have, or a duplicate member / dangling
        rel target at all (HARD codes: those are never carried over).

Exit codes of the command: 0 clean, 1 findings, 2 unreadable input (util.open_zip).
"""
import argparse
import copy
import io
import json
import posixpath
import re
import sys
import zipfile
from collections import Counter
from pathlib import Path
from urllib.parse import unquote

from lxml import etree

from deckkit import util
from deckkit.util import DeckError

R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
P14_NS = "http://schemas.microsoft.com/office/powerpoint/2010/main"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
RT = R_NS + "/"
HARD = {"dup-member", "rel-target-missing"}  # never saved, even if the input already had them
NON_FINITE = {"nan", "inf", "+inf", "-inf", "infinity", "+infinity", "-infinity"}
# Attributes (local names) that hold numbers in PresentationML/DrawingML. number-invalid looks at
# these only: names, alt text, titles and font names are free text ("NaN" is a fine shape name).
NUMERIC_ATTRS = frozenset("""
    x y z cx cy w h l t r b rot ang sz spc kern baseline val lvl marL marR indent dur delay dly
    dist dir blurRad sx sy kx ky fov zoom startAngle endAngle pos num denom
""".split())
# (element, attribute) pairs whose name is in NUMERIC_ATTRS but whose value is free text:
# p:tag/@val (custom tag), p:strVal/@val (string animation value)
FREE_TEXT_ATTRS = frozenset({(f"{{{P_NS}}}tag", "val"), (f"{{{P_NS}}}strVal", "val")})
SLIDE_RE = re.compile(r"^ppt/slides/[^/]+\.xml$")
HEX6 = re.compile(r"^[0-9A-Fa-f]{6}$")

# ST_ShapeType (ECMA-376 dml-main.xsd): the only valid a:prstGeom/@prst values
PRST = frozenset("""
    line lineInv triangle rtTriangle rect diamond parallelogram trapezoid nonIsoscelesTrapezoid
    pentagon hexagon heptagon octagon decagon dodecagon star4 star5 star6 star7 star8 star10 star12
    star16 star24 star32 roundRect round1Rect round2SameRect round2DiagRect snipRoundRect snip1Rect
    snip2SameRect snip2DiagRect plaque ellipse teardrop homePlate chevron pieWedge pie blockArc
    donut noSmoking rightArrow leftArrow upArrow downArrow stripedRightArrow notchedRightArrow
    bentUpArrow leftRightArrow upDownArrow leftUpArrow leftRightUpArrow quadArrow leftArrowCallout
    rightArrowCallout upArrowCallout downArrowCallout leftRightArrowCallout upDownArrowCallout
    quadArrowCallout bentArrow uturnArrow circularArrow leftCircularArrow leftRightCircularArrow
    curvedRightArrow curvedLeftArrow curvedUpArrow curvedDownArrow swooshArrow cube can
    lightningBolt heart sun moon smileyFace irregularSeal1 irregularSeal2 foldedCorner bevel frame
    halfFrame corner diagStripe chord arc leftBracket rightBracket leftBrace rightBrace bracketPair
    bracePair straightConnector1 bentConnector2 bentConnector3 bentConnector4 bentConnector5
    curvedConnector2 curvedConnector3 curvedConnector4 curvedConnector5 callout1 callout2 callout3
    accentCallout1 accentCallout2 accentCallout3 borderCallout1 borderCallout2 borderCallout3
    accentBorderCallout1 accentBorderCallout2 accentBorderCallout3 wedgeRectCallout
    wedgeRoundRectCallout wedgeEllipseCallout cloudCallout cloud ribbon ribbon2 ellipseRibbon
    ellipseRibbon2 leftRightRibbon verticalScroll horizontalScroll wave doubleWave plus
    flowChartProcess flowChartDecision flowChartInputOutput flowChartPredefinedProcess
    flowChartInternalStorage flowChartDocument flowChartMultidocument flowChartTerminator
    flowChartPreparation flowChartManualInput flowChartManualOperation flowChartConnector
    flowChartPunchedCard flowChartPunchedTape flowChartSummingJunction flowChartOr flowChartCollate
    flowChartSort flowChartExtract flowChartMerge flowChartOfflineStorage flowChartOnlineStorage
    flowChartMagneticTape flowChartMagneticDisk flowChartMagneticDrum flowChartDisplay
    flowChartDelay flowChartAlternateProcess flowChartOffpageConnector actionButtonBlank
    actionButtonHome actionButtonHelp actionButtonInformation actionButtonForwardNext
    actionButtonBackPrevious actionButtonEnd actionButtonBeginning actionButtonReturn
    actionButtonDocument actionButtonSound actionButtonMovie gear6 gear9 funnel mathPlus mathMinus
    mathMultiply mathDivide mathEqual mathNotEqual cornerTabs squareTabs plaqueTabs chartX
    chartStar chartPlus
""".split())


def _f(code, part, msg):
    return {"code": code, "part": part, "msg": msg}


def _name(x):
    return etree.QName(x).localname


class _Pkg:
    def __init__(self, zf):
        self.zf = zf
        self.names = [i.filename for i in zf.infolist() if not i.filename.endswith("/")]
        self.set = set(self.names)
        self._xml = {}
        self.why = {}  # member -> why xml() gave None, when not plain "not well-formed"

    def xml(self, name):
        """Parsed root of a member, or None when it is missing, not well-formed or uses DTD
        entities (OPC forbids a DOCTYPE; a save by python-pptx drops it and leaves the `&x;`
        reference undefined, so such a part is as unreadable as a syntax error)."""
        if name not in self._xml:
            try:
                parser = etree.XMLParser(resolve_entities=False, no_network=True)
                root = etree.fromstring(self.zf.read(name), parser)
                ent = next(root.iter(etree.Entity), None)
                if root.getroottree().docinfo.doctype or ent is not None:
                    self.why[name] = ("declares a DOCTYPE / uses entity reference "
                                      f"{ent.text if ent is not None else '&...;'} "
                                      "(not allowed in OOXML parts)")
                    root = None
                self._xml[name] = root
            except (etree.XMLSyntaxError, KeyError, RuntimeError, zipfile.BadZipFile,
                    EOFError, ValueError):
                self._xml[name] = None
        return self._xml[name]


def _part_of_rels(rels_name):
    """'ppt/slides/_rels/s1.xml.rels' -> 'ppt/slides/s1.xml'; '_rels/.rels' -> ''."""
    d, base = posixpath.split(rels_name)
    return posixpath.join(posixpath.dirname(d), base[:-len(".rels")])


def _resolve(part, target):
    target = unquote(target.split("#")[0])
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(posixpath.dirname(part), target))


def _read_rels(pkg, findings):
    """{part: [{id, type, ext, target (resolved member name, None if external)}]}."""
    out = {}
    for name in dict.fromkeys(pkg.names):
        if not name.endswith(".rels"):
            continue
        root = pkg.xml(name)
        if root is None:
            findings.append(_f("xml-syntax", name, "relationships part is not well-formed XML"
                               + (f": {pkg.why[name]}" if name in pkg.why else "")))
            continue
        part, seen, rels = _part_of_rels(name), set(), []
        for rel in root.iter(f"{{{PKG_REL_NS}}}Relationship"):
            rid = rel.get("Id")
            if rid in seen:
                findings.append(_f("rid-duplicate", name, f"duplicate relationship Id {rid}"))
            seen.add(rid)
            ext = rel.get("TargetMode") == "External"
            rels.append({"id": rid, "type": rel.get("Type", ""), "ext": ext,
                         "target": None if ext else _resolve(part, rel.get("Target", ""))})
        out[part] = rels
    return out


def _rels_name(part):
    return posixpath.join(posixpath.dirname(part), "_rels", posixpath.basename(part) + ".rels")


def _check_rel_targets(pkg, rels, findings):
    for part, lst in rels.items():
        for r in lst:
            if r["target"] is not None and r["target"] not in pkg.set:
                findings.append(_f("rel-target-missing", _rels_name(part),
                                   f"{r['id']} -> {r['target']}: no such member"))


def _check_content_types(pkg, findings):
    ct = "[Content_Types].xml"
    root = pkg.xml(ct)
    if root is None:
        findings.append(_f("content-type-missing", "[Content_Types].xml",
                           "missing or not well-formed"
                           + (f": {pkg.why[ct]}" if ct in pkg.why else "")))
        return
    defaults = {d.get("Extension", "").lower() for d in root.iter(f"{{{CT_NS}}}Default")}
    overrides = [o.get("PartName", "").lstrip("/") for o in root.iter(f"{{{CT_NS}}}Override")]
    for o in overrides:
        if o not in pkg.set:
            findings.append(_f("override-missing-part", "[Content_Types].xml",
                               f"Override for {o}, which is not in the package"))
    covered = set(overrides)
    for n in dict.fromkeys(pkg.names):
        if n == "[Content_Types].xml" or n in covered or n.startswith("[trash]/"):  # PowerPoint's
            continue
        base = posixpath.basename(n)
        ext = base.rsplit(".", 1)[-1].lower() if "." in base else ""
        if ext not in defaults:
            findings.append(_f("content-type-missing", n, f"no Default for .{ext} and no Override"))


def _check_part_xml(name, root, rel_ids, findings):
    """One pass over a part: r:* ids, txBody, colours, numbers, tblPr, prst, shape ids."""
    is_slide = bool(SLIDE_RE.match(name))
    ids = Counter()
    rkey = "{%s}" % R_NS
    fallback = f"{{{MC_NS}}}Fallback"
    for el in root.iter():
        tag = el.tag
        if not isinstance(tag, str):
            continue
        for k, v in el.attrib.items():
            if k.startswith(rkey) and v and v not in rel_ids:
                findings.append(_f("rid-dangling", name,
                                   f"{_name(el)}@r:{k[len(rkey):]}={v} has no relationship"))
            if v.strip().lower() in NON_FINITE and _name(k) in NUMERIC_ATTRS \
                    and (tag, _name(k)) not in FREE_TEXT_ATTRS:
                findings.append(_f("number-invalid", name, f"{_name(el)}@{_name(k)}={v}"))
        if tag in (f"{{{P_NS}}}txBody", f"{{{A_NS}}}txBody"):
            if el.find(f"{{{A_NS}}}p") is None:
                findings.append(_f("empty-txbody", name, f"{_name(el)} has no a:p"))
        elif tag == f"{{{A_NS}}}srgbClr":
            if not HEX6.match(el.get("val", "")):
                findings.append(_f("color-invalid", name,
                                   f"srgbClr val={el.get('val')!r} is not 6 hex digits"))
        elif tag == f"{{{A_NS}}}tblPr":
            if len(el.findall(f"{{{A_NS}}}tableStyleId")) > 1:
                findings.append(_f("tablestyle-duplicate", name,
                                   "a:tblPr has more than one a:tableStyleId"))
        elif tag == f"{{{A_NS}}}prstGeom":
            if el.get("prst") not in PRST:
                findings.append(_f("prst-invalid", name,
                                   f"prstGeom prst={el.get('prst')!r} is not an ST_ShapeType"))
        elif is_slide and tag == f"{{{P_NS}}}cNvPr":
            if not any(a.tag == fallback for a in el.iterancestors()):
                ids[el.get("id")] += 1
    for sid, n in ids.items():
        if n > 1:
            findings.append(_f("shape-id-duplicate", name, f"shape id {sid} used {n} times"))


def _check_presentation(pkg, rels, findings):
    main = next((r["target"] for r in rels.get("", []) if r["type"] == RT + "officeDocument"),
                "ppt/presentation.xml")
    root = pkg.xml(main) if main in pkg.set else None
    if root is None:
        return
    ns = {"p": P_NS}
    sld = [e.get("id") for e in root.findall("p:sldIdLst/p:sldId", ns)]
    for sid, n in Counter(sld).items():
        if n > 1:
            findings.append(_f("sldid-duplicate", main, f"sldId id={sid} appears {n} times"))
    for sid in dict.fromkeys(sld):
        if not (sid or "").isdigit() or not 256 <= int(sid) < 2**31:
            findings.append(_f("sldid-range", main, f"sldId id={sid} outside 256..2147483647"))
    mst = [e.get("id") for e in root.findall("p:sldMasterIdLst/p:sldMasterId", ns)]
    for sid, n in Counter(mst).items():
        if n > 1:
            findings.append(_f("sldmasterid-duplicate", main,
                               f"sldMasterId id={sid} appears {n} times"))
    known = set(sld)
    for e in root.iter(f"{{{P14_NS}}}sectionLst"):
        for s in e.iter(f"{{{P14_NS}}}sldId"):
            if s.get("id") not in known:
                findings.append(_f("section-sldid-missing", main,
                                   f"section lists sldId {s.get('id')}, which is not in sldIdLst"))


def _check_slides(pkg, rels, findings):
    slides = [n for n in dict.fromkeys(pkg.names) if SLIDE_RE.match(n) and n in rels]
    for s in slides:
        layouts = [r for r in rels[s] if r["type"] == RT + "slideLayout"]
        if len(layouts) != 1:
            findings.append(_f("layout-rel", s, f"{len(layouts)} slideLayout relationships (need 1)"))
        for r in rels[s]:
            if r["type"] != RT + "notesSlide" or r["target"] not in pkg.set:
                continue
            back = _owner_slides(pkg, rels, r["target"])
            if back != [s]:
                findings.append(_f("notes-backref", r["target"],
                                   f"notes slide of {s} points back to {back or 'no slide'}"))
    for part in rels:
        if not part.startswith("ppt/notesSlides/"):
            continue
        for tgt in _owner_slides(pkg, rels, part):
            if tgt in pkg.set:
                fwd = [x["target"] for x in rels.get(tgt, []) if x["type"] == RT + "notesSlide"]
                if part not in fwd:
                    findings.append(_f("notes-backref", part,
                                       f"{tgt} does not reference this notes slide"))


def _owner_slides(pkg, rels, notes):
    """Slides a notes slide names as its owner: its slide relationships that its XML does not use.
    A slide rel whose rId the XML names (r:id on a:hlinkClick) is a hyperlink, which PowerPoint
    writes into notes pages too."""
    root = pkg.xml(notes)
    rkey = "{%s}" % R_NS
    used = set() if root is None else {v for el in root.iter() for k, v in el.attrib.items()
                                       if k.startswith(rkey)}
    return sorted({r["target"] for r in rels.get(notes, [])
                   if r["type"] == RT + "slide" and r["id"] not in used})


def _structural(pkg):
    findings = []
    for n, c in Counter(pkg.names).items():
        if c > 1:
            findings.append(_f("dup-member", n, f"zip member {n} appears {c} times"))
    rels = _read_rels(pkg, findings)
    _check_rel_targets(pkg, rels, findings)
    _check_content_types(pkg, findings)
    for name in dict.fromkeys(pkg.names):
        if not name.endswith(".xml") or name == "[Content_Types].xml":
            continue
        root = pkg.xml(name)
        if root is None:
            findings.append(_f("xml-syntax", name, pkg.why.get(name, "not well-formed XML")))
            continue
        _check_part_xml(name, root, {r["id"] for r in rels.get(name, [])}, findings)
    _check_presentation(pkg, rels, findings)
    _check_slides(pkg, rels, findings)
    return findings


def _open(src):
    if isinstance(src, zipfile.ZipFile):
        return src, False
    if isinstance(src, (bytes, bytearray)):
        return zipfile.ZipFile(io.BytesIO(src)), True
    return zipfile.ZipFile(src), True


def check_package(src, xsd=False):
    """See the module docstring. A file that is not a zip gives one 'not-a-zip' finding."""
    try:
        zf, own = _open(src)
    except (zipfile.BadZipFile, OSError) as e:
        return [_f("not-a-zip", "<bytes>" if isinstance(src, (bytes, bytearray)) else str(src),
                   str(e))]
    try:
        pkg = _Pkg(zf)
        findings = _structural(pkg)
        if xsd:
            findings += _xsd_findings(pkg)
        return findings
    finally:
        if own:
            zf.close()


def new_findings(findings, baseline):
    """Findings whose (code, msg) the baseline does not have."""
    have = {(f["code"], f["msg"]) for f in baseline}
    return [f for f in findings if (f["code"], f["msg"]) not in have]


def _summary(findings, head):
    lines = [f"{head}: {len(findings)} finding(s)"]
    lines += [f"  {f['code']}: {f['part']}: {f['msg']}" for f in findings[:10]]
    if len(findings) > 10:
        lines.append(f"  ... and {len(findings) - 10} more")
    return "\n".join(lines)


def guard(out, src=None):
    """Refuse (DeckError, exit 1) to save `out` if it has findings the input `src` lacked."""
    found = check_package(out)
    if not found:
        return
    before = check_package(src) if src is not None else []
    soft = new_findings([f for f in found if f["code"] not in HARD], before)
    bad = [f for f in found if f["code"] in HARD] + soft
    if bad:
        raise DeckError(_summary(bad, "refusing to save a package that fails `deck check`"), 1)


def refuse_duplicate_members(names):
    """DeckError (exit 1, same message as guard) when `names` (members about to be written) holds a
    name twice. For writers that copy the input zip member by member: zipfile warns on stderr when
    it writes a duplicate, so refuse before the first write."""
    dup = [_f("dup-member", n, f"zip member {n} appears {c} times")
           for n, c in Counter(names).items() if c > 1]
    if dup:
        raise DeckError(_summary(dup, "refusing to save a package that fails `deck check`"), 1)


# -- H18: ECMA-376 transitional schemas ---------------------------------------------------------

SCHEMA_DIR = Path(__file__).resolve().parent / "schemas"
XSD_NS = {P_NS, A_NS, R_NS, "http://schemas.openxmlformats.org/officeDocument/2006/sharedTypes",
          "http://schemas.openxmlformats.org/drawingml/2006/chart",
          "http://schemas.openxmlformats.org/drawingml/2006/diagram",
          "http://schemas.openxmlformats.org/drawingml/2006/picture",
          "http://schemas.openxmlformats.org/drawingml/2006/lockedCanvas",
          "http://www.w3.org/XML/1998/namespace"}

def _pct_1000_to_percent(v):
    """'100000' -> '100%': PowerPoint writes a:buSzPct/@val as integer 1/1000 percent (the
    ST_TextBulletSizeDecimal form, 25000..400000), but the ECMA schema types that attribute with
    the "N%" pattern member only (CT_TextBulletSizePercent -> ST_TextBulletSizePercent), so every
    PowerPoint-saved bullet size is a false positive. Rewriting the value keeps the 25%..400% range
    check. The vendored XSD files stay unedited."""
    return f"{round(int(v) / 1000)}%" if re.fullmatch(r"\d+", v) else v


# {(namespace, element local name, attribute): fix(value) -> value}, applied before validation
XSD_VALUE_OVERRIDES = {(A_NS, "buSzPct", "val"): _pct_1000_to_percent}
XSD_PART_RE = re.compile(r"^ppt/(slides|slideLayouts|slideMasters)/[^/]+\.xml$")
_schema = []


def _load_schema():
    if not _schema:
        _schema.append(etree.XMLSchema(etree.parse(str(SCHEMA_DIR / "pml.xsd"))))
    return _schema[0]


def _simplify(root):
    """Make a real-world part checkable against the plain ECMA schema, in place: resolve
    mc:AlternateContent (Fallback children, else the Choice's) and drop elements/attributes of
    namespaces the vendored schemas do not cover (p14, p15, a14, mc:Ignorable, ...)."""
    alt = f"{{{MC_NS}}}AlternateContent"
    for ac in list(root.iter(alt)):
        parent = ac.getparent()
        if parent is None:
            continue
        pick = ac.find(f"{{{MC_NS}}}Fallback")
        if pick is None:
            pick = ac.find(f"{{{MC_NS}}}Choice")
        i = parent.index(ac)
        kids = [] if pick is None else list(pick)
        parent.remove(ac)
        for k, kid in enumerate(kids):
            parent.insert(i + k, kid)
    for el in list(root.iter()):
        if not isinstance(el.tag, str):
            continue
        for k in [k for k in el.attrib if k.startswith("{") and k[1:].split("}")[0] not in XSD_NS]:
            del el.attrib[k]
        for (ns, tag, attr), fix in XSD_VALUE_OVERRIDES.items():
            if el.tag == f"{{{ns}}}{tag}" and attr in el.attrib:
                el.set(attr, fix(el.get(attr)))
        if etree.QName(el).namespace not in XSD_NS and el.getparent() is not None:
            el.getparent().remove(el)
    return root


def _xsd_findings(pkg):
    schema, out = _load_schema(), []
    for name in dict.fromkeys(pkg.names):
        if not XSD_PART_RE.match(name):
            continue
        root = pkg.xml(name)
        if root is None:
            continue  # reported as xml-syntax by the structural pass
        tree = etree.ElementTree(_simplify(copy.deepcopy(root)))
        if not schema.validate(tree):
            for e in schema.error_log:
                out.append({"code": "xsd", "part": name, "msg": e.message, "line": e.line})
    return out


# -- command ------------------------------------------------------------------------------------

def main(argv=None):
    ap = argparse.ArgumentParser(prog="deck check", description=__doc__.split("\n\n")[0])
    ap.add_argument("input", help="pptx to check (never modified)")
    ap.add_argument("--json", action="store_true", help="print the findings as a JSON list")
    ap.add_argument("--xsd", action="store_true",
                    help="also validate slides/layouts/masters against the ECMA-376 schemas")
    ap.add_argument("--baseline", metavar="IN.pptx",
                    help="report only findings that IN.pptx does not have")
    a = ap.parse_args(argv)
    with util.open_zip(a.input) as zf:
        findings = check_package(zf, xsd=a.xsd)
    if a.baseline:
        with util.open_zip(a.baseline) as zf:
            findings = new_findings(findings, check_package(zf, xsd=a.xsd))
    if a.json:
        print(json.dumps(findings, indent=1, ensure_ascii=False))
    else:
        for f in findings:
            print(f"{f['code']}: {f['part']}: {f['msg']}")
    if findings:
        print(f"{len(findings)} finding(s)", file=sys.stderr)
        return 1
    if not a.json:
        print("ok")
    return 0


if __name__ == "__main__":
    sys.exit(main())
