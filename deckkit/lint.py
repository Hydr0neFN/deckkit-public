"""deck lint — deterministic layout checks for a pptx (optionally against its rendered PDF).

`deck lint IN.pptx [--pdf rendered.pdf] [--png-dir DIR] [--min-font 12] [--config lint.yaml]
                   [--json] [--slides 3,5-7]`

Every rule is one small function that returns uniform finding dicts
`{slide, shape_id, rule, severity, msg}`; suppression, slide filtering and output are applied in
one place (`run`). When `--pdf` is given the rendered PDF is the ground truth: `overflow-pdf`
replaces the `overflow-est` estimate on the pages it covers, `overlap` is confirmed (or dropped)
by where the text actually rendered, and rendered font sizes feed `small-font`.
"""
import argparse
import io
import json
import os
import re
import sys
import unicodedata
from collections import Counter, defaultdict
from statistics import median
from pathlib import Path

from deckkit.util import EMU_PER_IN, EMU_PER_PT, NS, load, parse_slide_list

A = "{%s}" % NS["a"]
P = "{%s}" % NS["p"]
C = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"

DEFAULTS = {"min_font": 12.0, "overlap_min_frac": 0.10, "pdf_tol_in": 0.05, "suppress": []}
SYMBOL_FONTS = {"symbol", "wingdings", "wingdings 2", "wingdings 3", "webdings",
                "marlett", "mt extra"}
NON_CONTENT_PH = {"ftr", "dt", "sldNum", "hdr"}
TITLE_PH = {"title", "ctrTitle"}


def note(msg):
    print(msg, file=sys.stderr)


def finding(slide, shape_id, rule, severity, msg):
    return {"slide": slide, "shape_id": shape_id, "rule": rule, "severity": severity, "msg": msg}


def fmt_in(emu):
    return f"{emu / EMU_PER_IN:.2f}"


# --------------------------------------------------------------------------- shape model

class Box:
    """One shape with its geometry in slide coordinates (EMU)."""

    def __init__(self, shape, x, y, w, h, rot, groups, slide_no):
        self.shape = shape
        self.id = shape.shape_id
        self.name = shape.name
        self.x, self.y, self.w, self.h = x, y, w, h
        self.rot = rot
        self.groups = groups          # tuple of enclosing group shape ids
        self.slide_no = slide_no
        self.el = shape._element
        self.is_group = self.el.tag == P + "grpSp"
        self.is_table = self.el.find(".//" + A + "tbl") is not None
        self.ph_type = _ph_type(self.el)
        self.text = _shape_text(self.el)
        self.norm = norm_text(self.text)

    @property
    def x1(self):
        return self.x + self.w

    @property
    def y1(self):
        return self.y + self.h

    @property
    def area(self):
        return max(self.w, 0) * max(self.h, 0)

    @property
    def has_text(self):
        return bool(self.text.strip()) and not self.is_group

    def label(self):
        return f'#{self.id} "{self.name}"'


def _ph_type(el):
    ph = el.find(f"./{P}nvSpPr/{P}nvPr/{P}ph")
    if ph is None:
        ph = el.find(f".//{P}nvPr/{P}ph")
    if ph is None:
        return None
    return ph.get("type", "body")


def _shape_text(el):
    """Visible text of a shape (or table), paragraphs joined by newlines."""
    if el.tag == P + "grpSp":
        return ""
    paras = []
    for p in el.iter(A + "p"):
        paras.append("".join(t.text or "" for t in p.iter(A + "t")))
    return "\n".join(paras)


def norm_text(s):
    return re.sub(r"\s+", "", unicodedata.normalize("NFKC", s or "")).casefold()


def _xfrm(el):
    for path in (f"./{P}spPr/{A}xfrm", f"./{P}grpSpPr/{A}xfrm", f"./{P}xfrm"):
        x = el.find(path)
        if x is not None:
            return x
    return None


def _ints(node, a, b):
    if node is None:
        return None
    try:
        return int(node.get(a)), int(node.get(b))
    except (TypeError, ValueError):
        return None


def walk(shapes, slide_no, xf=None, groups=(), grot=0.0):
    """Yield Box for every shape (groups and their children), in slide coordinates."""
    for sh in shapes:
        try:
            x, y, w, h = sh.left, sh.top, sh.width, sh.height
        except Exception:  # noqa: BLE001 - malformed geometry: skip the shape
            continue
        if None in (x, y, w, h):
            continue
        if xf is not None:
            x, y, w, h = xf(x, y, w, h)
        try:
            rot = float(sh.rotation or 0.0)
        except Exception:  # noqa: BLE001
            rot = 0.0
        box = Box(sh, x, y, w, h, (rot + grot) % 360, groups, slide_no)
        yield box
        if box.is_group:
            g = _xfrm(sh._element)
            off, ext = _ints(g.find(A + "off"), "x", "y"), _ints(g.find(A + "ext"), "cx", "cy")
            choff = _ints(g.find(A + "chOff"), "x", "y") or off
            chext = _ints(g.find(A + "chExt"), "cx", "cy") or ext
            if not (off and ext and choff and chext):
                continue
            sx = ext[0] / chext[0] if chext[0] else 1.0
            sy = ext[1] / chext[1] if chext[1] else 1.0

            def local(cx, cy, cw, chh, off=off, choff=choff, sx=sx, sy=sy):
                return (off[0] + (cx - choff[0]) * sx, off[1] + (cy - choff[1]) * sy,
                        cw * sx, chh * sy)

            def compose(cx, cy, cw, chh, local=local, outer=xf):
                r = local(cx, cy, cw, chh)
                return outer(*r) if outer else r

            yield from walk(sh.shapes, slide_no, compose, groups + (box.id,), box.rot)


class Slide:
    def __init__(self, no, slide, prs, total=None):
        self.no = no
        self.total = total or no
        self.slide = slide
        self.sw, self.sh = prs.slide_width, prs.slide_height
        self.boxes = list(walk(slide.shapes, no))
        self.hidden = slide._element.get("show") == "0"
        self._regions = None
        self._inherited = None

    def text_boxes(self):
        return [b for b in self.boxes if b.has_text]

    def regions(self):
        """Every box text may legitimately render in: slide, layout and master shapes."""
        if self._regions is None:
            regs = [(b.x, b.y, b.x1, b.y1) for b in self.boxes]
            try:
                layout = self.slide.slide_layout
                for src in (layout.shapes, layout.slide_master.shapes):
                    regs += [(b.x, b.y, b.x1, b.y1) for b in walk(src, self.no)]
            except Exception:  # noqa: BLE001
                pass
            self._regions = regs
        return self._regions


# --------------------------------------------------------------------------- geometry helpers

def inter_area(a, b):
    w = min(a[2], b[2]) - max(a[0], b[0])
    h = min(a[3], b[3]) - max(a[1], b[1])
    return w * h if w > 0 and h > 0 else 0


def rect(b):
    return (b.x, b.y, b.x1, b.y1)


def contains(outer, inner, tol=0):
    return (inner[0] >= outer[0] - tol and inner[1] >= outer[1] - tol and
            inner[2] <= outer[2] + tol and inner[3] <= outer[3] + tol)


def outside_by(outer, inner):
    """How far inner sticks out of outer, per side (EMU, >= 0)."""
    return {"left": max(0, outer[0] - inner[0]), "top": max(0, outer[1] - inner[1]),
            "right": max(0, inner[2] - outer[2]), "bottom": max(0, inner[3] - outer[3])}


def dist(r, pt):
    dx = max(r[0] - pt[0], 0, pt[0] - r[2])
    dy = max(r[1] - pt[1], 0, pt[1] - r[3])
    return (dx * dx + dy * dy) ** 0.5


MIN_OVERLAP_DEPTH = 0.1 * EMU_PER_IN


def label_clear_of_text(small, big):
    """A small box lying (mostly) inside a bigger text box, away from the bigger box's
    estimated text: e.g. a tag in the empty right part of a wide title box."""
    if small.area > 0.25 * big.area or inter_area(rect(small), rect(big)) < 0.85 * small.area:
        return False
    ink = ink_estimate(big)
    pad = 0.05 * EMU_PER_IN
    if ink is None:
        return False
    return not inter_area((ink[0] - pad, ink[1] - pad, ink[2] + pad, ink[3] + pad), rect(small))


def is_background(b, s):
    return b.area >= 0.9 * s.sw * s.sh


def centred_in(inner, outer):
    if not contains(rect(outer), rect(inner), tol=0.02 * EMU_PER_IN):
        return False
    cx = abs((inner.x + inner.w / 2) - (outer.x + outer.w / 2))
    cy = abs((inner.y + inner.h / 2) - (outer.y + outer.h / 2))
    return cx <= 0.1 * outer.w + 0.05 * EMU_PER_IN and cy <= 0.1 * outer.h + 0.05 * EMU_PER_IN


# --------------------------------------------------------------------------- text helpers

def body_pr(el):
    return el.find(f".//{P}txBody/{A}bodyPr")


def autofit_kind(el):
    bp = body_pr(el)
    if bp is None:
        return None
    for kind in ("noAutofit", "normAutofit", "spAutoFit"):
        if bp.find(A + kind) is not None:
            return kind
    return None


def font_scale(el):
    bp = body_pr(el)
    na = bp.find(A + "normAutofit") if bp is not None else None
    if na is not None and na.get("fontScale"):
        try:
            return int(na.get("fontScale")) / 100000.0
        except ValueError:
            pass
    return 1.0


def run_sizes(el):
    """(size_pt, text) for every run with an explicit size and visible text."""
    out = []
    for r in list(el.iter(A + "r")) + list(el.iter(A + "fld")):
        t = "".join(x.text or "" for x in r.iter(A + "t"))
        rpr = r.find(A + "rPr")
        if t.strip() and rpr is not None and rpr.get("sz"):
            try:
                out.append((int(rpr.get("sz")) / 100.0, t))
            except ValueError:
                pass
    return out


LINE_EM = 1.1          # line pitch used by the estimate (PowerPoint single spacing ~1.1-1.2)
CJK_RE = re.compile(r"[ᄀ-ᇿ⺀-鿿가-힯豈-﫿︰-﹏"
                    r"＀-￯\U00020000-\U0003ffff]")


def char_em(ch, caps):
    if CJK_RE.match(ch) or unicodedata.east_asian_width(ch) in ("F", "W"):
        return 1.0
    if ch.isspace():
        return 0.28
    return 0.62 if caps else 0.5


FONT_EXTS = {".ttf", ".otf", ".ttc", ".otc"}
_FONT_INDEX = None      # (family, italic) -> [(weight, path, font number)]; built once per process
_FONT_METRICS = {}      # (family, bold, italic) -> FontMetrics | None
POWERPOINT_FONTS = Path("/Applications/Microsoft PowerPoint.app/Contents/Resources/DFonts")


def font_dirs():
    """Folders searched for font files, each real folder once (symlinked duplicates dropped)."""
    home = Path.home()
    dirs = [Path("/System/Library/Fonts"), Path("/System/Library/Fonts/Supplemental"),
            Path("/Library/Fonts"), home / "Library/Fonts", POWERPOINT_FONTS]
    # other Office apps ship the same DFonts folder; Office downloads cloud fonts per user
    dirs += sorted(Path("/Applications").glob("Microsoft */Contents/Resources/DFonts"))
    dirs += sorted((home / "Library/Group Containers/UBF8T346G9.Office/FontCache").glob("*/CloudFonts"))
    win = os.environ.get("WINDIR")
    if win:
        dirs.append(Path(win) / "Fonts")
    local = os.environ.get("LOCALAPPDATA")
    if local:
        dirs.append(Path(local) / "Microsoft/Windows/Fonts")
    dirs += [Path("/usr/share/fonts"), home / ".fonts"]
    out, seen = [], set()
    for d in dirs:
        try:
            key = os.path.realpath(d)
        except OSError:
            key = str(d)
        if key not in seen:
            seen.add(key)
            out.append(d)
    return out


def _face_style(font):
    """(weight, italic) of one font: OS/2 usWeightClass and italic bit, else the style name."""
    nm = font["name"]
    style = (nm.getDebugName(17) or nm.getDebugName(2) or "").casefold()
    italic = "italic" in style or "oblique" in style
    weight = 700 if "bold" in style else 400
    try:
        os2 = font["OS/2"]
        weight = os2.usWeightClass or weight
        italic = italic or bool(os2.fsSelection & 1)
    except Exception:  # noqa: BLE001 - no OS/2 table: keep the style-name guess
        pass
    return weight, italic


def _family_names(nm):
    """Every family name of a font: legacy (nameID 1) and typographic (nameID 16), in all
    languages and platforms, so localized names (微软雅黑, 游ゴシック) resolve like the English one."""
    names = set()
    for rec in nm.names:
        if rec.nameID in (1, 16):
            try:
                names.add(rec.toUnicode().strip())
            except Exception:  # noqa: BLE001 - undecodable name record: skip it
                continue
    return {n for n in names if n}


def _font_index():
    """Scan the system font folders once and index every face under each of its family names
    (nameID 1 and 16, all languages), with weight and italic flag."""
    global _FONT_INDEX
    if _FONT_INDEX is not None:
        return _FONT_INDEX
    _FONT_INDEX = idx = {}
    try:
        from fontTools.ttLib import TTCollection, TTFont
    except ImportError:
        return idx
    done = set()                        # real paths: folders nest (Fonts / Fonts/Supplemental)
    for d in font_dirs():
        if not d.is_dir():
            continue
        for p in sorted(d.rglob("*")):
            if p.suffix.lower() not in FONT_EXTS:
                continue
            real = os.path.realpath(p)
            if real in done:
                continue
            done.add(real)
            try:
                if p.suffix.lower() in (".ttc", ".otc"):
                    fonts = list(TTCollection(str(p), lazy=True).fonts)
                else:
                    fonts = [TTFont(str(p), lazy=True)]
                for num, f in enumerate(fonts):
                    nm = f["name"]
                    weight, italic = _face_style(f)
                    for fam in _family_names(nm):
                        idx.setdefault((fam.casefold(), italic), []).append((weight, p, num))
            except Exception:  # noqa: BLE001 - unreadable font file: ignore
                continue
    return idx


def find_font_file(family, bold=False, italic=False):
    """(path, font number) of the system font file for a family and style, or None.
    Tries the usual file names first, then the name tables of all installed fonts, choosing
    the face whose weight is closest to regular (400) / bold (700); a missing italic face
    falls back to the upright one."""
    fam = family.casefold()
    stem = family + (" Bold" if bold else "") + (" Italic" if italic else "")
    for d in font_dirs():
        for ext in (".ttf", ".otf"):
            if (d / (stem + ext)).is_file():
                return d / (stem + ext), 0
    target = 700 if bold else 400
    for it in ((italic, False) if italic else (False,)):
        cands = _font_index().get((fam, it))
        if cands:
            _, path, num = min(cands, key=lambda c: abs(c[0] - target))
            return path, num
    for d in font_dirs():
        for ext in (".ttf", ".otf"):
            if (d / (family + ext)).is_file():
                return d / (family + ext), 0
    return None


class FontMetrics:
    """Advance widths (in em) of one font file."""

    def __init__(self, font):
        self.cmap = font.getBestCmap() or {}
        self.hmtx = font["hmtx"]
        self.upem = font["head"].unitsPerEm

    def em(self, ch):
        gid = self.cmap.get(ord(ch))
        if gid is None or gid not in self.hmtx.metrics:
            return None
        return self.hmtx[gid][0] / self.upem


def font_metrics(face):
    """FontMetrics for a (family, bold, italic) face, or None when the file is not found
    (callers then use the flat estimate)."""
    if face is None:
        return None
    key = (face[0].casefold(), face[1], face[2])
    if key not in _FONT_METRICS:
        m = None
        try:
            from fontTools.ttLib import TTCollection, TTFont
            hit = find_font_file(*face)
            if hit:
                path, num = hit
                if path.suffix.lower() in (".ttc", ".otc"):
                    m = FontMetrics(TTCollection(str(path), lazy=True).fonts[num])
                else:
                    m = FontMetrics(TTFont(str(path), lazy=True))
        except Exception:  # noqa: BLE001 - no fontTools / unreadable file: estimate
            m = None
        _FONT_METRICS[key] = m
    return _FONT_METRICS[key]


def seg_em(ch, caps, face):
    """Width of a character in em: the real glyph advance when the run's font is installed,
    else the flat estimate. face = (latin face, east-asian face) of the run, either may be None."""
    if face is not None:
        m = font_metrics(face[1] if CJK_RE.match(ch) else face[0])
        if m is not None:
            w = m.em(ch.upper() if caps else ch)
            if w is not None:
                return w
    return char_em(ch, caps)


TOKEN_RE = re.compile(r"[\u1100-\u11ff\u2e80-\u9fff\uac00-\ud7af\uf900-\ufaff\uff00-\uffef]"
                      r"|\S+|\s+")


def wrap_lines(segs, width_emu, wrap=True):
    """Greedy word wrap estimate. segs: [(text, size_pt, caps, face)] of one paragraph.
    Returns (lines, widest line in EMU)."""
    toks = [(tok, size * EMU_PER_PT, caps, face) for text, size, caps, face in segs
            for tok in TOKEN_RE.findall(text)]
    if not wrap or width_emu <= 0:
        w = sum(sum(seg_em(c, caps, face) for c in tok) * em for tok, em, caps, face in toks)
        return 1, w
    lines, cur, widest = 1, 0.0, 0.0
    for tok, em, caps, face in toks:
        tw = sum(seg_em(c, caps, face) for c in tok) * em
        if tok.isspace():
            cur += tw
            continue
        if cur + tw <= width_emu or cur == 0:
            if cur == 0 and tw > width_emu:      # a single long word breaks across lines
                extra = int(tw // width_emu)
                lines += extra
                cur = tw - extra * width_emu
            else:
                cur += tw
        else:
            widest = max(widest, cur)
            lines += 1
            cur = tw
    return lines, max(widest, cur)


def _lvl_size(root, lvl):
    """sz (pt) of lvl<lvl>pPr/defRPr under a list-style element, or None."""
    d = root.find(f"{A}lvl{lvl}pPr/{A}defRPr") if root is not None else None
    if d is not None and d.get("sz"):
        try:
            return int(d.get("sz")) / 100.0
        except ValueError:
            pass
    return None


def _ph_of(el):
    return el.find(f".//{P}nvPr/{P}ph")


def _find_ph(shapes_el, ph):
    """The placeholder of a layout / master matching a slide / layout placeholder: same idx,
    else same type (title and ctrTitle count as one, every body-like type as body)."""
    def kind(t):
        return {"ctrTitle": "title", "subTitle": "body", "obj": "body", None: "body"}.get(t, t)
    cands = [e for e in shapes_el.iter(P + "sp") if _ph_of(e) is not None]
    for e in cands:
        if _ph_of(e).get("idx") is not None and _ph_of(e).get("idx") == ph.get("idx"):
            return e
    for e in cands:
        if kind(_ph_of(e).get("type")) == kind(ph.get("type")):
            return e
    return None


def inherited_sizes(shape):
    """Lookup chain of the sizes a shape's text inherits when the run, paragraph and the
    shape's own list style set none: [list-style element, ...] from nearest to farthest
    (layout placeholder, master placeholder, master text style by placeholder kind, the
    presentation's default text style). [] when the parts cannot be read."""
    try:
        el = shape._element
        part = shape.part
        chain = []
        ph = _ph_of(el)
        if ph is not None:
            layout = part.slide.slide_layout
            lph = _find_ph(layout._element, ph)
            if lph is not None:
                chain.append(lph.find(f".//{A}lstStyle"))
            master = layout.slide_master
            mph = _find_ph(master._element, _ph_of(lph) if lph is not None else ph)
            if mph is not None:
                chain.append(mph.find(f".//{A}lstStyle"))
            t = ph.get("type")
            style = ("titleStyle" if t in ("title", "ctrTitle") else
                     "otherStyle" if t in ("dt", "ftr", "sldNum", "hdr") else "bodyStyle")
            chain.append(master._element.find(f"{P}txStyles/{P}{style}"))
        chain.append(part.package.presentation_part._element.find(f"{P}defaultTextStyle"))
        return [c for c in chain if c is not None]
    except Exception:  # noqa: BLE001 - detached shape / unreadable parts: caller's default
        return []


def para_size(p, el, default, inherited=()):
    for r in p.iter(A + "rPr"):
        if r.get("sz"):
            return int(r.get("sz")) / 100.0
    epr = p.find(A + "endParaRPr")
    if epr is not None and epr.get("sz"):
        return int(epr.get("sz")) / 100.0
    lvl = 1
    ppr = p.find(A + "pPr")
    if ppr is not None and ppr.get("lvl"):
        lvl = int(ppr.get("lvl")) + 1
    d = el.find(f".//{A}lstStyle/{A}lvl{lvl}pPr/{A}defRPr")
    if d is not None and d.get("sz"):
        return int(d.get("sz")) / 100.0
    for root in inherited:
        sz = _lvl_size(root, lvl)
        if sz:
            return sz
    return default


def theme_fonts(shape):
    """{'mj-lt', 'mn-lt', 'mj-ea', 'mn-ea'} -> typeface of the theme the shape's slide (or layout,
    or master) belongs to; scripts the theme leaves empty are absent."""
    try:
        part = shape.part
    except Exception:  # noqa: BLE001
        return {}
    cached = getattr(part, "_deckkit_theme_fonts", None)
    if cached is not None:
        return cached
    fonts = {}
    try:
        from lxml import etree
        from pptx.opc.constants import RELATIONSHIP_TYPE as RT
        stack, seen, theme = [part], set(), None
        while stack and theme is None:
            cur = stack.pop()
            if id(cur) in seen:
                continue
            seen.add(id(cur))
            for rel in cur.rels.values():
                if rel.is_external:
                    continue
                if rel.reltype == RT.THEME:
                    theme = rel.target_part
                    break
                if rel.reltype in (RT.SLIDE_LAYOUT, RT.SLIDE_MASTER):
                    stack.append(rel.target_part)
        if theme is not None:
            root = etree.fromstring(theme.blob)
            for key, tag in (("mj", "majorFont"), ("mn", "minorFont")):
                node = root.find(f".//{A}fontScheme/{A}{tag}")
                for sub, name in (("lt", "latin"), ("ea", "ea")):
                    el = node.find(A + name) if node is not None else None
                    if el is not None and el.get("typeface"):
                        fonts[f"{key}-{sub}"] = el.get("typeface")
    except Exception:  # noqa: BLE001 - unreadable theme: runs fall back to the flat estimate
        fonts = {}
    try:
        part._deckkit_theme_fonts = fonts
    except Exception:  # noqa: BLE001
        pass
    return fonts


def _typeface(rpr, tag, default_key, theme):
    """Concrete typeface of a run for a:latin / a:ea: the explicit one (theme references
    resolved), else the theme's body font (heading font for titles) named by default_key."""
    node = rpr.find(A + tag) if rpr is not None else None
    tf = node.get("typeface") if node is not None else None
    if not tf:
        tf = "+" + default_key
    if tf.startswith("+"):
        return theme.get(tf[1:])
    return tf


def para_segments(p, el, default, theme=None, inherited=()):
    """[(text, size_pt, all_caps, face)] per run; runs without a size use the paragraph's.
    face = ((typeface, bold, italic) for latin text, same for east-asian text) or None; faces
    come from the run's explicit fonts, else the slide theme (heading font in title
    placeholders, body font elsewhere)."""
    psize = para_size(p, el, default, inherited)
    theme = theme or {}
    key = "mj" if _ph_type(el) in TITLE_PH else "mn"
    segs = []
    for r in p:
        if r.tag not in (A + "r", A + "fld"):
            continue
        t = "".join(x.text or "" for x in r.iter(A + "t"))
        rpr = r.find(A + "rPr")
        size, caps = psize, False
        bi = (False, False)
        if rpr is not None:
            caps = rpr.get("cap") == "all"
            bi = (rpr.get("b") in ("1", "true"), rpr.get("i") in ("1", "true"))
            try:
                size = int(rpr.get("sz")) / 100.0 if rpr.get("sz") else psize
            except ValueError:
                pass
        lat, ea = _typeface(rpr, "latin", key + "-lt", theme), _typeface(rpr, "ea", key + "-ea", theme)
        face = ((lat, *bi) if lat else None, (ea, *bi) if ea else None)
        if t:
            segs.append((t, size, caps, face if any(face) else None))
    return segs, psize


def text_extent(b, default=18.0):
    """Estimated (need_h, widest_w, insets) of a shape's text, or None if unknown."""
    bp = body_pr(b.el)
    if bp is None or bp.get("vert") not in (None, "horz"):
        return None

    def ins(k, d):
        try:
            return int(bp.get(k)) if bp.get(k) is not None else d
        except ValueError:
            return d
    li, ri = ins("lIns", 91440), ins("rIns", 91440)
    ti, bi = ins("tIns", 45720), ins("bIns", 45720)
    wrap = bp.get("wrap") != "none"
    width = b.w - li - ri
    total, widest = 0.0, 0.0
    theme = theme_fonts(b.shape)
    inherited = inherited_sizes(b.shape)
    for p in b.el.iter(A + "p"):
        segs, psize = para_segments(p, b.el, default, theme, inherited)
        if segs:
            n, w = wrap_lines(segs, width, wrap)
            top = max(sz for _, sz, _, _ in segs)
        else:
            n, w, top = 1, 0.0, psize
        widest = max(widest, w)
        total += n * top * LINE_EM * EMU_PER_PT
    return total + ti + bi, widest, (li, ti, ri, bi)


def ink_estimate(b):
    """Estimated rectangle the text of a shape occupies (EMU), honouring alignment/anchor."""
    ext = text_extent(b)
    if ext is None:
        return None
    need, widest, (li, ti, ri, bi) = ext
    inner_w = max(b.w - li - ri, 0)
    w = min(widest, inner_w)
    h = min(need - ti - bi, b.h - ti - bi) if need - ti - bi > 0 else 0
    algn = {x.get("algn") for x in b.el.iter(A + "pPr")} - {None}
    if algn == {"ctr"}:
        x0 = b.x + li + (inner_w - w) / 2
    elif algn == {"r"}:
        x0 = b.x1 - ri - w
    elif algn <= {"l", "just"}:
        x0 = b.x + li
    else:
        return None
    anchor = body_pr(b.el).get("anchor", "t")
    inner_h = b.h - ti - bi
    y0 = b.y + ti + {"ctr": (inner_h - h) / 2, "b": inner_h - h}.get(anchor, 0)
    return (x0, y0, x0 + w, y0 + h)


# --------------------------------------------------------------------------- XML rules

def picture_content_inside(b, page, tol):
    """True for a picture whose frame bleeds off the slide but whose visible pixels (the
    non-transparent bounding box, after crop) all lie on the slide: the overhang is empty
    margin. False when unknown (opaque image, unreadable image)."""
    if b.el.tag != P + "pic":
        return False
    try:
        from PIL import Image
        img = Image.open(io.BytesIO(b.shape.image.blob))
        if "A" not in img.getbands():
            return False
        bbox = img.getchannel("A").point(lambda v: 255 if v > 8 else 0).getbbox()
        iw, ih = img.size
    except Exception:  # noqa: BLE001
        return False
    if bbox is None:
        return True                                   # fully transparent: nothing to show
    src = b.el.find(f"{P}blipFill/{A}srcRect")
    crop = {k: int(src.get(k, 0)) / 100000.0 if src is not None else 0.0 for k in "ltrb"}
    fw, fh = 1 - crop["l"] - crop["r"], 1 - crop["t"] - crop["b"]
    if fw <= 0 or fh <= 0:
        return False
    vis = (b.x + b.w * (bbox[0] / iw - crop["l"]) / fw, b.y + b.h * (bbox[1] / ih - crop["t"]) / fh,
           b.x + b.w * (bbox[2] / iw - crop["l"]) / fw, b.y + b.h * (bbox[3] / ih - crop["t"]) / fh)
    vis = (max(vis[0], b.x), max(vis[1], b.y), min(vis[2], b.x1), min(vis[3], b.y1))
    xf = _xfrm(b.el)
    if xf is not None and xf.get("flipH") in ("1", "true"):      # mirrored inside the frame
        vis = (b.x + b.x1 - vis[2], vis[1], b.x + b.x1 - vis[0], vis[3])
    if xf is not None and xf.get("flipV") in ("1", "true"):
        vis = (vis[0], b.y + b.y1 - vis[3], vis[2], b.y + b.y1 - vis[1])
    return contains(page, vis, tol)


def rule_off_slide(s, cfg, ctx):
    out = []
    tol = 0.02 * EMU_PER_IN
    for b in s.boxes:
        if b.groups or b.rot or b.w <= 0 or b.h <= 0:
            continue
        page = (0, 0, s.sw, s.sh)
        if contains(page, rect(b), tol):
            continue
        visible = inter_area(page, rect(b))
        if visible and picture_content_inside(b, page, tol):
            continue
        o = outside_by(page, rect(b))
        sides = ", ".join(f"{k} {fmt_in(v)} in" for k, v in o.items() if v > tol)
        if visible == 0:
            out.append(finding(s.no, b.id, "off-slide", "warn",
                               f"{b.label()} lies entirely outside the slide ({sides})"))
        else:
            sev = "error" if b.has_text else "warn"
            out.append(finding(s.no, b.id, "off-slide", sev,
                               f"{b.label()} extends beyond the slide edge ({sides})"))
    return out


def rule_overlap(s, cfg, ctx):
    out = []
    cands = [b for b in s.text_boxes() if not b.rot and not is_background(b, s) and b.area > 0]
    frac_min = float(cfg["overlap_min_frac"])
    for i, a in enumerate(cands):
        for b in cands[i + 1:]:
            if set(a.groups) & set(b.groups):
                continue
            if b.id in a.groups or a.id in b.groups:
                continue
            ia = inter_area(rect(a), rect(b))
            if not ia:
                continue
            ix = min(a.x1, b.x1) - max(a.x, b.x)
            iy = min(a.y1, b.y1) - max(a.y, b.y)
            if min(ix, iy) < MIN_OVERLAP_DEPTH:
                continue                 # boxes only share a thin edge strip (stacked tightly)
            frac = ia / min(a.area, b.area)
            if frac <= frac_min:
                continue
            if centred_in(a, b) or centred_in(b, a):
                continue
            if label_clear_of_text(a, b) or label_clear_of_text(b, a):
                continue
            lower, upper = a, b          # document order = z-order; later is on top
            sev, extra = "warn", ""
            pdf = ctx.get("pdf")
            if pdf and s.no in pdf.pages:
                verdict = pdf.collide(s, lower, upper)
                if verdict is False:
                    continue
                if verdict:
                    sev, extra = "error", f"; rendered: {verdict}"
            out.append(finding(s.no, upper.id, "overlap", sev,
                               f"{upper.label()} overlaps {lower.label()} by {frac:.0%} of the "
                               f"smaller box{extra}"))
    return out


def rule_small_font(s, cfg, ctx):
    out = []
    lim = float(cfg["min_font"])
    skip = {b.id for b, _ in pagenum_candidates(s)}
    skip |= {b.id for b in s.boxes if b.ph_type in NON_CONTENT_PH}
    for b in s.boxes:
        if b.is_group or b.id in skip:
            continue
        scale = font_scale(b.el)
        sizes = [(sz * scale, t) for sz, t in run_sizes(b.el)]
        small = [x for x in sizes if x[0] < lim - 0.01]
        if small:
            sz, t = min(small)
            how = f" (autofit shrinks to {scale:.0%})" if scale < 1 else ""
            out.append(finding(s.no, b.id, "small-font", "warn",
                               f"{b.label()} has text at {sz:g} pt < {lim:g} pt{how}: "
                               f"{t.strip()[:40]!r}"))
    pdf = ctx.get("pdf")
    if pdf and s.no in pdf.pages:
        seen = {x["shape_id"] for x in out}
        for sid, (sz, t) in pdf.min_sizes(s).items():
            if sid not in seen and sid not in skip and sz < lim - 0.5:
                b = next(x for x in s.boxes if x.id == sid)
                out.append(finding(s.no, sid, "small-font", "warn",
                                   f"{b.label()} renders at {sz:.1f} pt < {lim:g} pt: "
                                   f"{t.strip()[:40]!r}"))
    return out


def rule_overflow_est(s, cfg, ctx):
    pdf = ctx.get("pdf")
    if pdf and s.no in pdf.pages:      # the rendered PDF is the ground truth for this slide
        return []
    out = []
    for b in s.text_boxes():
        if b.is_table or b.rot or b.h <= 0 or b.w <= 0:
            continue
        kind = autofit_kind(b.el)
        if kind in ("normAutofit", "spAutoFit"):
            continue
        if b.ph_type is not None and kind != "noAutofit":
            continue            # placeholder autofit is inherited from the layout: unknown
        ext = text_extent(b)
        if ext is None:
            continue
        need = ext[0]
        if need > b.h + max(0.15 * EMU_PER_IN, 0.15 * b.h):
            out.append(finding(s.no, b.id, "overflow-est", "warn",
                               f"{b.label()} text needs ~{fmt_in(need)} in but the box is "
                               f"{fmt_in(b.h)} in tall (estimate, autofit off)"))
    return out


def rule_empty_placeholder(s, cfg, ctx):
    out = []
    for b in s.boxes:
        if b.ph_type is None or b.ph_type in NON_CONTENT_PH or b.is_group:
            continue
        if b.el.tag != P + "sp" or b.text.strip():
            continue
        out.append(finding(s.no, b.id, "empty-placeholder", "warn",
                           f"{b.label()} is an empty {b.ph_type} placeholder"))
    return out


COVER_MAX_CHARS = 80
COVER_MAX_OTHER_CHARS = 60      # longest other text box on a sparse (cover / closing) slide
COVER_MAX_OTHER_BOXES = 4


def top_band_title(s):
    """The text box used as a title: top band, large type (largest explicit run >= 20 pt)."""
    for b in s.text_boxes():
        sizes = [sz for sz, _ in run_sizes(b.el)]
        if b.y < 0.2 * s.sh and b.y1 <= 0.3 * s.sh and sizes and max(sizes) >= 20:
            return b, max(sizes)
    return None


def deck_title_pt(slides, ctx):
    """The deck's usual title size: median of the title text sizes found by the rules above
    (title placeholders with explicit runs, top-band text boxes); 24 pt when none."""
    if "title_pt" not in ctx:
        sizes = []
        for s in slides:
            hit = top_band_title(s)
            if hit:
                sizes.append(hit[1])
                continue
            for b in s.boxes:
                if b.ph_type in TITLE_PH and b.text.strip() and run_sizes(b.el):
                    sizes.append(max(sz for sz, _ in run_sizes(b.el)))
                    break
        ctx["title_pt"] = median(sizes) if sizes else 24.0
    return ctx["title_pt"]


BACKUP_RE = re.compile(r"^\W*(back-?up|appendix|appendices|annex|supplementary|anhang|annexe|"
                       r"apéndice|附录|附錄|备份|備份|付録|バックアップ)", re.IGNORECASE)
CLOSING_RE = re.compile(r"^\W*(thank\s*you|thanks|questions\b|q\s*&\s*a\b|danke|vielen\s+dank|merci|"
                        r"gracias|grazie|obrigad|谢谢|謝謝|感谢|ありがとう|감사)", re.IGNORECASE)


def backup_start(slides, ctx):
    """Number of the first slide of the trailing backup / appendix block (a slide whose heading
    starts with Backup, Appendix, ...), or None; slide 1 never starts one."""
    if "backup_start" not in ctx:
        ctx["backup_start"] = None
        for s in slides[1:]:
            if any(len(b.text.strip()) <= 40 and BACKUP_RE.match(b.text.strip())
                   for b in s.text_boxes() if b.ph_type not in NON_CONTENT_PH):
                ctx["backup_start"] = s.no
                break
    return ctx["backup_start"]


def cover_or_closing_title(s, ctx):
    """First or last slide of a multi-slide deck: a short text box in at least the deck's title
    size stands in for the title (cover and "Thank you" slides put it mid-slide). A closing slide
    that backup / appendix slides follow counts too: the slide just before the backup block, or
    any slide whose big text is a closing phrase (Thank you, Questions?, ...)."""
    if s.total < 2:
        return False
    closing_phrase = any(CLOSING_RE.match(b.text.strip()) for b in s.text_boxes()
                         if len(b.text.strip()) <= COVER_MAX_CHARS)
    before_backup = backup_start(ctx["slides"], ctx) == s.no + 1
    if s.no not in (1, s.total) and not closing_phrase and not before_backup:
        return False
    if any(b.is_table or (b.el.tag == P + "graphicFrame" and b.el.find(f".//{C}chart") is not None)
           for b in s.boxes):
        return False                      # a table or chart makes it a content slide
    need = deck_title_pt(ctx["slides"], ctx)
    content = [b for b in s.text_boxes()
               if b.ph_type not in NON_CONTENT_PH and not PAGENUM_RE.match(b.text.strip())]
    for b in content:
        if len(b.text.strip()) > COVER_MAX_CHARS:
            continue
        sizes = [sz for sz, _ in run_sizes(b.el)]
        if not sizes or max(sizes) < need:
            continue
        rest = [o for o in content if o is not b]
        if (len(rest) <= COVER_MAX_OTHER_BOXES
                and all(len(o.text.strip()) <= COVER_MAX_OTHER_CHARS for o in rest)):
            return True                   # sparse: title-like text plus a few short lines
    return False


def rule_no_title(s, cfg, ctx):
    for b in s.boxes:
        if b.ph_type in TITLE_PH and b.text.strip():
            return []
    if top_band_title(s) or cover_or_closing_title(s, ctx):
        return []
    return [finding(s.no, None, "no-title", "warn", "slide has no title (no filled title "
                    "placeholder)")]


def rule_font_mix(s, cfg, ctx):
    fams = Counter()
    for b in s.boxes:
        if b.is_group:
            continue
        for r in b.el.iter(A + "r"):
            t = "".join(x.text or "" for x in r.iter(A + "t"))
            rpr = r.find(A + "rPr")
            if not t.strip() or rpr is None:
                continue
            lat = rpr.find(A + "latin")
            face = lat.get("typeface") if lat is not None else None
            if not face or face.startswith("+") or face.casefold() in SYMBOL_FONTS:
                continue
            fams[face.casefold()] += 1
    if len(fams) > 3:
        return [finding(s.no, None, "font-mix", "warn",
                        f"{len(fams)} font families on one slide: {', '.join(sorted(fams))}")]
    return []


PAGENUM_RE = re.compile(r"^\d{1,3}$")


def pagenum_candidates(s):
    out = []
    for b in s.boxes:
        if b.groups or b.is_group or b.is_table or b.el.tag != P + "sp":
            continue
        if b.el.find(f".//{A}fld") is not None:
            continue              # a slide-number field numbers itself
        t = b.text.strip()
        if PAGENUM_RE.match(t) and b.y + b.h / 2 >= 0.8 * s.sh:
            out.append((b, int(t)))
    return out


def deck_pagenum_seq(slides, cfg, ctx):
    per = {s.no: pagenum_candidates(s) for s in slides}
    xs = [b.x for c in per.values() for b, _ in c]
    if not xs:
        return []
    tol = 0.05 * EMU_PER_IN
    best_x, best_n = None, 0
    for x in xs:
        n = sum(1 for c in per.values() if any(abs(b.x - x) <= tol for b, _ in c))
        if n > best_n:
            best_x, best_n = x, n
    if best_n < 2:
        return []
    seq = []
    for no in sorted(per):
        hits = [(b, v) for b, v in per[no] if abs(b.x - best_x) <= tol]
        if len(hits) == 1:
            seq.append((no, hits[0][0], hits[0][1]))
    offs = [v - no for no, _, v in seq]
    if len(set(offs)) == 1:
        return []                                   # follows slide positions (any start)
    vals = [v for _, _, v in seq]
    if all(b - a == 1 for a, b in zip(vals, vals[1:])):
        return []                                   # consecutive, unnumbered slides skipped
    mode = Counter(offs).most_common(1)[0][0]
    out = []
    for no, b, v in seq:
        if v - no != mode:
            out.append(finding(no, b.id, "pagenum-seq", "error",
                               f"page number box {b.label()} reads {v}, expected {no + mode} "
                               f"(sequence {vals})"))
    return out


SLIDE_RULES = [rule_off_slide, rule_overlap, rule_small_font, rule_overflow_est,
               rule_empty_placeholder, rule_no_title, rule_font_mix]
DECK_RULES = [deck_pagenum_seq]


# --------------------------------------------------------------------------- PDF ground truth

class PdfTruth:
    """Rendered text spans per slide, mapped to shape boxes by geometry and text."""

    def __init__(self, path, slides, selected, cfg):
        import pymupdf
        self.doc = pymupdf.open(str(path))
        self.tol = float(cfg["pdf_tol_in"]) * EMU_PER_IN
        self.pages = {}
        n, allno = self.doc.page_count, [s.no for s in slides]
        visible = [s.no for s in slides if not s.hidden]
        if n == len(allno):
            order = allno
        elif n == len(visible):
            order = visible
        elif n == len(selected):
            order = list(selected)
        else:
            note(f"lint: PDF has {n} pages but the deck has {len(allno)} slides "
                 f"({len(visible)} visible); PDF checks skipped")
            order = []
        self.pages = {no: i for i, no in enumerate(order)}
        self._spans = {}
        self._owned = {}

    def spans(self, s):
        """[(rect_emu, text, size_pt)] for the slide's page: tight boxes of visible glyphs."""
        if s.no in self._spans:
            return self._spans[s.no]
        page = self.doc[self.pages[s.no]]
        pr = page.rect
        kx, ky = s.sw / pr.width, s.sh / pr.height     # EMU per PDF point
        k = (kx + ky) / 2
        out = []
        for blk in page.get_text("rawdict").get("blocks", []):
            for line in blk.get("lines", []):
                for sp in line.get("spans", []):
                    chars = [c for c in sp.get("chars", []) if not c["c"].isspace()]
                    if not chars:
                        continue
                    size = sp.get("size", 0)
                    x0 = min(c["bbox"][0] for c in chars)
                    x1 = max(c["bbox"][2] for c in chars)
                    base = max(c["origin"][1] for c in chars)
                    y0, y1 = base - 0.7 * size, base + 0.1 * size
                    r = ((x0 - pr.x0) * kx, (y0 - pr.y0) * ky, (x1 - pr.x0) * kx,
                         (y1 - pr.y0) * ky)
                    text = "".join(c["c"] for c in sp["chars"])
                    out.append((r, text, size * k / EMU_PER_PT))
        self._spans[s.no] = out
        return out

    def owned(self, s):
        """[(span, owner Box | None, confident, inside_owner)] for the slide."""
        if s.no in self._owned:
            return self._owned[s.no]
        # Pass 1 gives each span to a shape holding its text whose box contains it. Pass 2
        # gives the remaining spans only to shapes with copies of that text still unaccounted
        # for, so a "Max" drawn inside a chart is not blamed on a "Max" text box elsewhere.
        # "Accounted for" = rendered inside the shape's own box. Spans inside a picture or
        # chart frame are never attributed to text shapes.
        tbs = s.text_boxes()
        spans = self.spans(s)
        res = [None] * len(spans)
        rendered = defaultdict(list)     # shape id -> normalised spans drawn inside its box
        media = [rect(b) for b in s.boxes
                 if b.el.tag in (P + "pic", P + "graphicFrame") and not b.is_table]
        keys = [norm_text(sp[1]) for sp in spans]
        for i, sp in enumerate(spans):
            t = keys[i]
            hit = [b for b in tbs if t and t in b.norm and contains(rect(b), sp[0], self.tol)]
            if hit:
                owner = min(hit, key=lambda b: b.area)
                rendered[owner.id].append(t)
                res[i] = (sp, owner, True, True)
        for i, sp in enumerate(spans):
            if res[i] is not None:
                continue
            r, t = sp[0], keys[i]
            if any(contains(m, r, self.tol) for m in media):
                res[i] = (sp, None, False, False)
                continue
            cands = [b for b in tbs
                     if t and b.norm.count(t) > "|".join(rendered[b.id]).count(t)]
            owner = None
            if cands:
                centre = ((r[0] + r[2]) / 2, (r[1] + r[3]) / 2)
                owner = min(cands, key=lambda b: dist(rect(b), centre))
                rendered[owner.id].append(t)
            confident = owner is not None and (len(t) >= 3 or len(cands) == 1)
            res[i] = (sp, owner, confident, False)
        self._owned[s.no] = res
        return res

    def ink(self, s, box):
        return [sp[0] for sp, o, conf, _ in self.owned(s) if o is box and conf]

    def collide(self, s, lower, upper):
        """True-ish description if the rendered text of two shapes collides, False if it
        rendered apart, None if the PDF cannot tell (no matched text)."""
        la, ua = self.ink(s, lower), self.ink(s, upper)
        if not la or not ua:
            return None
        eps = (0.01 * EMU_PER_IN) ** 2
        if any(inter_area(a, b) > eps for a in la for b in ua):
            return "text lines collide"
        if _has_fill(upper.el) and any(inter_area(rect(upper), a) > eps for a in la):
            return "filled shape covers text"
        return False

    def min_sizes(self, s):
        best = {}
        for (r, text, size), o, conf, _ in self.owned(s):
            if o is None or not conf or size <= 0:
                continue
            if o.id not in best or size < best[o.id][0]:
                best[o.id] = (size, text)
        return best


def _has_fill(el):
    sppr = el.find(P + "spPr")
    if sppr is not None:
        if sppr.find(A + "noFill") is not None:
            return False
        for k in ("solidFill", "gradFill", "blipFill", "pattFill"):
            if sppr.find(A + k) is not None:
                return True
    fr = el.find(f"{P}style/{A}fillRef")
    return fr is not None and fr.get("idx", "0") != "0"


def rule_overflow_pdf(s, cfg, ctx):
    pdf = ctx.get("pdf")
    if not pdf or s.no not in pdf.pages:
        return []
    page = (0, 0, s.sw, s.sh)
    regions = s.regions()
    tol = pdf.tol
    grouped = defaultdict(list)          # (shape_id) -> [(how_far, side, text, severity)]
    for (r, text, _), owner, confident, inside in pdf.owned(s):
        if inside:
            continue
        off_page = not contains(page, r, tol)
        if not off_page:
            if owner is None or not confident:
                if any(contains(g, r, tol) for g in regions):
                    continue
            ref = rect(owner) if owner is not None else None
        else:
            ref = page
        if ref is None:
            # unmatched text outside every box: attribute to the nearest text shape
            centre = ((r[0] + r[2]) / 2, (r[1] + r[3]) / 2)
            near = min(s.text_boxes(), key=lambda b: dist(rect(b), centre), default=None)
            owner = near
            ref = rect(near) if near is not None else page
        o = outside_by(ref, r)
        side, far = max(o.items(), key=lambda kv: kv[1])
        sev = "error"
        if (not off_page and owner is not None and autofit_kind(owner.el) == "spAutoFit"):
            sev = "warn"                  # grow-to-fit box saved with a stale size
        grouped[owner.id if owner is not None else None].append((far, side, text.strip(), sev,
                                                                 off_page))
    out = []
    for sid, items in grouped.items():
        far, side, text, _, _ = max(items, key=lambda x: x[0])
        sev = "error" if any(x[3] == "error" for x in items) else "warn"
        where = "the page" if all(x[4] for x in items) else "its box"
        b = next((x for x in s.boxes if x.id == sid), None)
        who = b.label() if b is not None else "text"
        out.append(finding(s.no, sid, "overflow-pdf", sev,
                           f"{who}: {len(items)} rendered text span(s) outside {where} "
                           f"(up to {fmt_in(far)} in past the {side} edge), e.g. "
                           f"{text[:40]!r}"))
    return out


SLIDE_RULES.append(rule_overflow_pdf)


# --------------------------------------------------------------------------- picture / colour rules

STRETCH_TOL = 0.05
SVG_NS = "{http://schemas.microsoft.com/office/drawing/2016/SVG/main}"
SVG_UNIT_PX = {"": 1.0, "px": 1.0, "pt": 4 / 3, "pc": 16.0, "in": 96.0, "cm": 96 / 2.54,
               "mm": 96 / 25.4, "q": 96 / 101.6}


def _svg_length(v):
    """A plain SVG length in px, or None (missing, percentage, em/ex, unparsable)."""
    m = re.fullmatch(r"\s*([+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?)\s*([a-zA-Z]*)\s*", v or "")
    if not m or m.group(2).lower() not in SVG_UNIT_PX:
        return None
    return float(m.group(1)) * SVG_UNIT_PX[m.group(2).lower()]


def svg_size(blob):
    """(width, height) of an SVG document: the viewBox, else width/height; None when unknown."""
    try:
        from lxml import etree
        root = etree.fromstring(blob, etree.XMLParser(resolve_entities=False, no_network=True))
    except Exception:  # noqa: BLE001 - not XML
        return None
    if etree.QName(root).localname != "svg":
        return None
    parts = re.split(r"[\s,]+", (root.get("viewBox") or "").strip())
    if len(parts) == 4:
        try:
            w, h = float(parts[2]), float(parts[3])
            if w > 0 and h > 0:
                return w, h
        except ValueError:
            pass
    w, h = _svg_length(root.get("width")), _svg_length(root.get("height"))
    return (w, h) if w and h and w > 0 and h > 0 else None


def picture_pixel_size(b, fill):
    """(w, h) of the picture's source image: the SVG when the picture carries an svgBlip (the PNG
    next to it is only a fallback), else the raster. None when unknown, linked or unreadable."""
    svg = fill.find(f".//{SVG_NS}svgBlip")
    if svg is not None:
        rid = svg.get(f"{{{NS['r']}}}embed")
        try:
            return svg_size(b.shape.part.related_part(rid).blob) if rid else None
        except Exception:  # noqa: BLE001 - dangling / external relationship
            return None
    try:
        from PIL import Image
        return Image.open(io.BytesIO(b.shape.image.blob)).size
    except Exception:  # noqa: BLE001 - linked or unreadable image
        return None


def rule_stretched_image(s, cfg, ctx):
    out = []
    for b in s.boxes:
        if b.el.tag != P + "pic" or b.w <= 0 or b.h <= 0:
            continue
        fill = b.el.find(f"{P}blipFill")
        if fill is None or fill.find(A + "tile") is not None:
            continue
        fr = fill.find(f"{A}stretch/{A}fillRect")
        if fr is not None and any(int(v) != 0 for v in fr.attrib.values()):
            continue                          # explicit inset: image is not filling the frame
        size = picture_pixel_size(b, fill)
        if size is None:
            continue
        iw, ih = size
        src = fill.find(A + "srcRect")
        crop = {k: int(src.get(k, 0)) / 100000.0 if src is not None else 0.0 for k in "ltrb"}
        vw, vh = iw * (1 - crop["l"] - crop["r"]), ih * (1 - crop["t"] - crop["b"])
        if vw <= 0 or vh <= 0 or not iw or not ih:
            continue
        # rotation turns the drawn picture as a whole: its own aspect is always the frame's w:h
        img_aspect, frame_aspect = vw / vh, b.w / b.h
        if abs(frame_aspect / img_aspect - 1) > STRETCH_TOL:
            out.append(finding(s.no, b.id, "stretched-image", "warn",
                               f"{b.label()} is drawn at {frame_aspect:.2f}:1 but the image is "
                               f"{img_aspect:.2f}:1 ({abs(frame_aspect / img_aspect - 1):.0%} "
                               f"distorted)"))
    return out


def rule_no_alt_text(s, cfg, ctx):
    out = []
    for b in s.boxes:
        is_chart = (b.el.tag == P + "graphicFrame" and
                    b.el.find(f".//{C}chart") is not None)
        if b.el.tag != P + "pic" and not is_chart:
            continue
        cnv = b.el.find(f".//{P}cNvPr")
        if cnv is None or (cnv.get("descr") or "").strip():
            continue
        if any(e.get("uri") == "{C183D7F6-B498-43B3-948B-1728B52AA6E4}"     # marked decorative
               for e in cnv.iter("{%s}ext" % NS["a"])):
            continue
        out.append(finding(s.no, b.id, "no-alt-text", "info",
                           f"{b.label()} ({'chart' if is_chart else 'picture'}) has no alt text"))
    return out


MIN_CONTRAST = 3.0


def srgb_fill(parent):
    """'RRGGBB' of an explicit opaque solid fill child of parent (a:solidFill/a:srgbClr), None
    for anything else (theme colour, transform, alpha, no fill, other fill kinds)."""
    if parent is None:
        return None
    sf = parent.find(A + "solidFill")
    if sf is None or len(sf) != 1 or sf[0].tag != A + "srgbClr" or len(sf[0]):
        return None
    v = sf[0].get("val") or ""
    return v.upper() if re.fullmatch(r"[0-9A-Fa-f]{6}", v) else None


def _fill_kind(sppr):
    """'solid' | 'none' | 'other' (gradient, picture, pattern) | None (unset: inherits)."""
    if sppr is None:
        return None
    for tag, kind in (("solidFill", "solid"), ("noFill", "none"), ("gradFill", "other"),
                      ("blipFill", "other"), ("pattFill", "other"), ("grpFill", "other")):
        if sppr.find(A + tag) is not None:
            return kind
    return None


def luminance(hexrgb):
    def ch(v):
        c = v / 255
        return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4
    r, g, b = (int(hexrgb[i:i + 2], 16) for i in (0, 2, 4))
    return 0.2126 * ch(r) + 0.7152 * ch(g) + 0.0722 * ch(b)


def contrast_ratio(a, b):
    hi, lo = sorted((luminance(a), luminance(b)), reverse=True)
    return (hi + 0.05) / (lo + 0.05)


def slide_bg_colour(s):
    bg = s.slide._element.find(f"{P}cSld/{P}bg/{P}bgPr")
    return srgb_fill(bg)


def _inherited_shapes(s):
    """Non-placeholder shapes the layout and master paint beneath the slide's own shapes
    (master shapes only while the layout and slide show them)."""
    if s._inherited is None:
        shapes = []
        try:
            layout = s.slide.slide_layout
            if s.slide._element.get("showMasterSp") != "0":
                if layout._element.get("showMasterSp") != "0":
                    shapes += list(walk(layout.slide_master.shapes, s.no))
                shapes += list(walk(layout.shapes, s.no))
        except Exception:  # noqa: BLE001 - unreadable layout: treat as nothing inherited
            shapes = []
        s._inherited = [o for o in shapes if o.ph_type is None]
    return s._inherited


def _covers(o, b):
    if o.is_group or o.area <= 0 or o.el.tag == P + "cxnSp":
        return False
    if o.el.tag in (P + "pic", P + "graphicFrame") or _has_fill(o.el):
        return inter_area(rect(o), rect(b)) >= 0.25 * b.area
    return False


def _drawn_under(s, b):
    """True if a picture, chart or filled shape beneath b (earlier on the slide, or inherited
    from the layout / master) covers >= 25% of b."""
    if b.area <= 0:
        return False
    if any(_covers(o, b) for o in _inherited_shapes(s)):
        return True
    for o in s.boxes:
        if o is b:
            break
        if o.id not in b.groups and _covers(o, b):
            return True
    return False


def rule_low_contrast(s, cfg, ctx):
    """Run colour vs the colour behind it, when both are explicit sRGB solid fills: the
    shape's own fill, else (shape has no fill of its own) the slide background."""
    out = []
    bg = slide_bg_colour(s)
    for b in s.boxes:
        if b.is_group or b.is_table or b.el.tag != P + "sp" or not b.has_text:
            continue
        sppr = b.el.find(P + "spPr")
        kind = _fill_kind(sppr)
        if kind == "solid":
            behind = srgb_fill(sppr)
        elif kind == "none" or (kind is None and b.ph_type is None and not _has_fill(b.el)):
            behind = bg
        else:
            behind = None
        if behind is not None and behind == bg and kind != "solid" and _drawn_under(s, b):
            behind = None                 # something painted beneath the text: colour unknown
        if behind is None:
            continue
        worst = None
        for r in b.el.iter(A + "r"):
            if not "".join(x.text or "" for x in r.iter(A + "t")).strip():
                continue
            fg = srgb_fill(r.find(A + "rPr"))
            if fg is None:
                continue
            ratio = contrast_ratio(fg, behind)
            if ratio < MIN_CONTRAST and (worst is None or ratio < worst[0]):
                worst = (ratio, fg)
        if worst:
            out.append(finding(s.no, b.id, "low-contrast", "warn",
                               f"{b.label()} text #{worst[1]} on #{behind} has contrast "
                               f"{worst[0]:.1f}:1 (< {MIN_CONTRAST:g}:1)"))
    return out


SLIDE_RULES += [rule_stretched_image, rule_no_alt_text, rule_low_contrast]


# --------------------------------------------------------------------------- config / driver

def load_config(path):
    cfg = dict(DEFAULTS)
    if path:
        import yaml
        data = yaml.safe_load(Path(path).read_text(encoding="utf-8")) or {}
        if not isinstance(data, dict):
            raise SystemExit(f"lint config {path}: expected a mapping")
        unknown = set(data) - set(DEFAULTS)
        if unknown:
            note(f"lint: ignoring unknown config keys {sorted(unknown)}")
        cfg.update({k: v for k, v in data.items() if k in DEFAULTS})
    cfg["suppress"] = list(cfg.get("suppress") or [])
    return cfg


def suppressed(f, entries):
    for e in entries:
        if not isinstance(e, dict) or e.get("rule") not in (None, f["rule"]):
            continue
        if "slide" in e and e["slide"] is not None and int(e["slide"]) != f["slide"]:
            continue
        if "shape" in e and e["shape"] is not None:
            want = e["shape"]
            if isinstance(want, str) and want.isdigit():
                want = int(want)
            if want != f["shape_id"] and want != f.get("_shape_name"):
                continue
        return True
    return False


def run(path, pdf=None, cfg=None, slides_arg=None):
    cfg = cfg or dict(DEFAULTS)
    prs = load(path)
    all_slides = [Slide(i, s, prs, len(prs.slides)) for i, s in enumerate(prs.slides, 1)]
    selected = parse_slide_list(slides_arg, len(all_slides))
    ctx = {"slides": all_slides}
    if pdf:
        ctx["pdf"] = PdfTruth(pdf, all_slides, selected, cfg)
    sel = set(selected)
    found = []
    for s in all_slides:
        if s.no not in sel:
            continue
        for rule in SLIDE_RULES:
            found.extend(rule(s, cfg, ctx))
    for rule in DECK_RULES:
        found.extend(x for x in rule(all_slides, cfg, ctx) if x["slide"] in sel)
    names = {(s.no, b.id): b.name for s in all_slides for b in s.boxes}
    for f in found:
        f["_shape_name"] = names.get((f["slide"], f["shape_id"]))
    found = [f for f in found if not suppressed(f, cfg["suppress"])]
    for f in found:
        f.pop("_shape_name", None)
    found.sort(key=lambda f: (f["slide"], f["shape_id"] is not None, f["shape_id"] or 0,
                              f["rule"]))
    return found


def flagged_slides(found):
    """Slides worth an image: any error, or a warn from a rule other than small-font (info
    findings never flag a slide)."""
    return sorted({f["slide"] for f in found
                   if f["severity"] == "error" or (f["severity"] == "warn"
                                                   and f["rule"] != "small-font")})


def png_for(png_dir, stem, n):
    d = Path(png_dir)
    for cand in (d / f"{stem}-{n:02d}.png", d / f"{stem}-{n:03d}.png", d / f"{stem}-{n}.png"):
        if cand.exists():
            return cand
    hits = sorted(d.glob(f"*-{n:02d}.png"))
    return hits[0] if len(hits) == 1 else None


def build_parser():
    ap = argparse.ArgumentParser(prog="deck lint", description=__doc__.splitlines()[0])
    ap.add_argument("input", help="pptx to check (never modified)")
    ap.add_argument("--pdf", help="rendered PDF of the same deck (ground truth for overflow)")
    ap.add_argument("--png-dir", help="list the flagged slides' PNGs from this directory (with --json: the "
                                         "\"flagged_pngs\" key)")
    ap.add_argument("--min-font", type=float, default=None, help="small-font limit in pt (12)")
    ap.add_argument("--config", help="lint.yaml: min_font, overlap_min_frac, pdf_tol_in, "
                                     "suppress: [{slide?, shape?, rule}]")
    ap.add_argument("--json", action="store_true", help="findings as a JSON list on stdout (with --png-dir: an object "
                    "{findings, flagged_pngs})")
    ap.add_argument("--slides", help="only these slides, e.g. 3,5-7")
    return ap


def main(argv=None):
    args = build_parser().parse_args(argv)
    src = Path(args.input)
    if not src.is_file():
        note(f"lint: no such file: {src}")
        return 2
    if args.pdf and not Path(args.pdf).is_file():
        note(f"lint: no such PDF: {args.pdf}")
        return 2
    try:
        cfg = load_config(args.config)
    except (OSError, ValueError) as e:
        note(f"lint: bad config: {e}")
        return 2
    if args.min_font is not None:
        cfg["min_font"] = args.min_font
    found = run(src, args.pdf, cfg, args.slides)
    pngs = []
    if args.png_dir:
        for n in flagged_slides(found):
            p = png_for(args.png_dir, src.stem, n)
            if p is not None:
                pngs.append(str(p))
            else:
                note(f"lint: no PNG for slide {n} in {args.png_dir}")
    if args.json and args.png_dir:       # one object, so stdout stays valid JSON
        print(json.dumps({"findings": found, "flagged_pngs": pngs}, ensure_ascii=False,
                         indent=1))
    elif args.json:
        print(json.dumps(found, ensure_ascii=False, indent=1))
    else:
        for f in found:
            sid = f"#{f['shape_id']}" if f["shape_id"] is not None else "-"
            print(f"S{f['slide']} {sid} {f['severity']} {f['rule']}: {f['msg']}")
        for p in pngs:
            print(p)
    errors = sum(f["severity"] == "error" for f in found)
    note(f"lint: {len(found)} finding(s), {errors} error(s)")
    return 1 if errors else 0


if __name__ == "__main__":
    sys.exit(main())
