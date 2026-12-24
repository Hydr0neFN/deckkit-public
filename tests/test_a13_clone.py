"""A13 / A13h: duplicate and import copy charts, SmartArt diagrams and video as a part graph.

Spec: ACCEPTANCE.md A13, A13h; DESIGN.md "Revision 2 - charts, SmartArt, media" and § apply.
Only the public entry points deckkit.apply.main and deckkit.render.main are used. Package
structure of every output is checked straight from the zip with lxml; chart values through
python-pptx. All fixtures are built here under tmp_path (python-pptx + hand-made diagram parts).
"""
import hashlib
import os
import posixpath
import sys
import zipfile
from itertools import combinations
from pathlib import Path

import pytest
import yaml
from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.opc.package import XmlPart
from pptx.oxml import parse_xml
from pptx.util import Inches

# --- namespaces, relationship types, content types (ECMA-376 / [MS-ODRAWXML]) -------------

R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PR_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
C_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
DGM_NS = "http://schemas.openxmlformats.org/drawingml/2006/diagram"
DSP_NS = "http://schemas.microsoft.com/office/drawing/2008/diagram"
P14_NS = "http://schemas.microsoft.com/office/powerpoint/2010/main"

RT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
RT_OFFICE_DOC = RT + "officeDocument"
RT_SLIDE = RT + "slide"
RT_LAYOUT = RT + "slideLayout"
RT_NOTES = RT + "notesSlide"
RT_CHART = RT + "chart"
RT_PACKAGE = RT + "package"
RT_IMAGE = RT + "image"
RT_VIDEO = RT + "video"
RT_AUDIO = RT + "audio"
RT_MEDIA = "http://schemas.microsoft.com/office/2007/relationships/media"
RT_DGM_DATA = RT + "diagramData"
RT_DGM_LAYOUT = RT + "diagramLayout"
RT_DGM_STYLE = RT + "diagramQuickStyle"
RT_DGM_COLORS = RT + "diagramColors"
RT_DGM_DRAWING = "http://schemas.microsoft.com/office/2007/relationships/diagramDrawing"

CT_CHART = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml"
CT_DGM_DATA = "application/vnd.openxmlformats-officedocument.drawingml.diagramData+xml"
CT_DGM_LAYOUT = "application/vnd.openxmlformats-officedocument.drawingml.diagramLayout+xml"
CT_DGM_STYLE = "application/vnd.openxmlformats-officedocument.drawingml.diagramStyle+xml"
CT_DGM_COLORS = "application/vnd.openxmlformats-officedocument.drawingml.diagramColors+xml"
CT_DGM_DRAWING = "application/vnd.ms-office.drawingml.diagramDrawing+xml"

DGM_ROLES = {  # dgm:relIds attribute -> (relationship type, content type)
    "dm": (RT_DGM_DATA, CT_DGM_DATA),
    "lo": (RT_DGM_LAYOUT, CT_DGM_LAYOUT),
    "qs": (RT_DGM_STYLE, CT_DGM_STYLE),
    "cs": (RT_DGM_COLORS, CT_DGM_COLORS),
}
MEDIA_RTS = {RT_IMAGE, RT_VIDEO, RT_AUDIO, RT_MEDIA}
NOT_CLONED_RTS = {RT_LAYOUT, RT_NOTES, RT_SLIDE}

# --- fixture data -----------------------------------------------------------------------------

CATS = ("Q1", "Q2", "Q3")
SRC_SERIES = (("TEST_MOCK_Alpha", (1.5, 2.5, 3.5)), ("TEST_MOCK_Beta", (10.0, 20.0, 30.0)))
DST_SERIES = (("TEST_MOCK_Gamma", (7.0, 8.0, 9.0)),)
SRC_MARK = b"TEST_MOCK_Alpha"
# python-pptx does not parse the movie; a few bytes with an .mp4 name are enough
SRC_MP4 = b"\x00\x00\x00\x18ftypmp42\x00\x00\x00\x00mp42isomTEST_MOCK_src_video"
DST_MP4 = b"\x00\x00\x00\x18ftypmp42\x00\x00\x00\x00mp42isomTEST_MOCK_dst_video"

DGM_DATA_XML = f"""<dgm:dataModel xmlns:dgm="{DGM_NS}" xmlns:a="{A_NS}" xmlns:r="{R_NS}">
  <dgm:ptLst>
    <dgm:pt modelId="{{00000000-0000-0000-0000-000000000001}}" type="doc">
      <dgm:prSet/><dgm:spPr/>
      <dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></dgm:t>
    </dgm:pt>
    <dgm:pt modelId="{{00000000-0000-0000-0000-000000000002}}">
      <dgm:prSet/>
      <dgm:spPr><a:blipFill><a:blip r:embed="PLACEHOLDER"/></a:blipFill></dgm:spPr>
      <dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>TEST_MOCK node</a:t></a:r></a:p></dgm:t>
    </dgm:pt>
  </dgm:ptLst>
  <dgm:cxnLst/>
  <dgm:bg/>
  <dgm:whole/>
  <dgm:extLst>
    <a:ext uri="{DSP_NS}">
      <dsp:dataModelExt xmlns:dsp="{DSP_NS}" relId="PLACEHOLDER" minVer="{DGM_NS}"/>
    </a:ext>
  </dgm:extLst>
</dgm:dataModel>"""
DGM_LAYOUT_XML = f'<dgm:layoutDef xmlns:dgm="{DGM_NS}" uniqueId="urn:TEST_MOCK/layout"><dgm:layoutNode name="root"/></dgm:layoutDef>'
DGM_STYLE_XML = f'<dgm:styleDef xmlns:dgm="{DGM_NS}" uniqueId="urn:TEST_MOCK/style"/>'
DGM_COLORS_XML = f'<dgm:colorsDef xmlns:dgm="{DGM_NS}" uniqueId="urn:TEST_MOCK/colors"/>'
DGM_DRAWING_XML = f"""<dsp:drawing xmlns:dsp="{DSP_NS}" xmlns:dgm="{DGM_NS}" xmlns:a="{A_NS}" xmlns:r="{R_NS}">
  <dsp:spTree>
    <dsp:nvGrpSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvGrpSpPr/></dsp:nvGrpSpPr>
    <dsp:grpSpPr/>
    <dsp:sp modelId="{{00000000-0000-0000-0000-000000000003}}">
      <dsp:nvSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvSpPr/></dsp:nvSpPr>
      <dsp:spPr>
        <a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm>
        <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
        <a:blipFill><a:blip r:embed="PLACEHOLDER"/></a:blipFill>
      </dsp:spPr>
    </dsp:sp>
  </dsp:spTree>
</dsp:drawing>"""
DGM_FRAME_XML = f"""<p:graphicFrame xmlns:p="{P_NS}" xmlns:a="{A_NS}" xmlns:r="{R_NS}">
  <p:nvGraphicFramePr><p:cNvPr id="{{id}}" name="TEST_MOCK Diagram"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
  <p:xfrm><a:off x="457200" y="5029200"/><a:ext cx="3657600" cy="1371600"/></p:xfrm>
  <a:graphic><a:graphicData uri="{DGM_NS}">
    <dgm:relIds xmlns:dgm="{DGM_NS}" r:dm="{{dm}}" r:lo="{{lo}}" r:qs="{{qs}}" r:cs="{{cs}}"/>
  </a:graphicData></a:graphic>
</p:graphicFrame>"""


def _png(path, color):
    Image.new("RGB", (64, 36), color).save(path)
    return path


def _add_chart(slide, series):
    data = CategoryChartData()
    data.categories = CATS
    for name, values in series:
        data.add_series(name, values)
    slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.5), Inches(1.5),
                           Inches(4.5), Inches(3.0), data)


def _add_video(slide, mp4, poster):
    slide.shapes.add_movie(str(mp4), Inches(5.2), Inches(1.5), Inches(4.0), Inches(2.25),
                           poster_frame_image=str(poster), mime_type="video/mp4")


def _add_smartart(slide, png):
    """Synthetic SmartArt: data/layout/quickStyle/colors from the slide (dgm:relIds), drawing
    linked from the slide and named by the data part's dsp:dataModelExt relId (as PowerPoint
    writes it); data and drawing both chain to one image part."""
    pkg = slide.part.package
    parts = {}
    for key, tmpl, ct, xml in (
        ("dm", "/ppt/diagrams/data%d.xml", CT_DGM_DATA, DGM_DATA_XML),
        ("lo", "/ppt/diagrams/layout%d.xml", CT_DGM_LAYOUT, DGM_LAYOUT_XML),
        ("qs", "/ppt/diagrams/quickStyle%d.xml", CT_DGM_STYLE, DGM_STYLE_XML),
        ("cs", "/ppt/diagrams/colors%d.xml", CT_DGM_COLORS, DGM_COLORS_XML),
        ("dr", "/ppt/diagrams/drawing%d.xml", CT_DGM_DRAWING, DGM_DRAWING_XML),
    ):
        el = parse_xml(xml.encode())
        parts[key] = (XmlPart(pkg.next_partname(tmpl), ct, pkg, el), el)
    image_part = pkg.get_or_add_image_part(str(png))
    for key in ("dm", "dr"):
        part, el = parts[key]
        el.find(f".//{{{A_NS}}}blip").set(f"{{{R_NS}}}embed", part.relate_to(image_part, RT_IMAGE))
    rids = {key: slide.part.relate_to(parts[key][0], DGM_ROLES[key][0]) for key in DGM_ROLES}
    rid_drawing = slide.part.relate_to(parts["dr"][0], RT_DGM_DRAWING)
    parts["dm"][1].find(f".//{{{DSP_NS}}}dataModelExt").set("relId", rid_drawing)
    sld = slide.element
    next_id = max(int(e.get("id")) for e in sld.iter(f"{{{P_NS}}}cNvPr")) + 1
    sld.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree").append(
        parse_xml(DGM_FRAME_XML.format(id=next_id, **rids).encode()))


def build_source(path, assets, with_diagram=True):
    """S1 title, S2 chart + video (+ diagram), S3 plain."""
    prs = Presentation()
    prs.slides.add_slide(prs.slide_layouts[0]).shapes.title.text = "TEST_MOCK source title"
    s2 = prs.slides.add_slide(prs.slide_layouts[5])
    s2.shapes.title.text = "TEST_MOCK objects"
    _add_chart(s2, SRC_SERIES)
    _add_video(s2, assets["src_mp4"], assets["src_poster"])
    if with_diagram:
        _add_smartart(s2, assets["dgm_png"])
    prs.slides.add_slide(prs.slide_layouts[5]).shapes.title.text = "TEST_MOCK tail"
    prs.save(path)
    return path


def build_dest(path, assets):
    """S1 title, S2 own chart + own video, so imported parts collide by name if not renamed."""
    prs = Presentation()
    prs.slides.add_slide(prs.slide_layouts[0]).shapes.title.text = "TEST_MOCK dest title"
    s2 = prs.slides.add_slide(prs.slide_layouts[5])
    s2.shapes.title.text = "TEST_MOCK dest objects"
    _add_chart(s2, DST_SERIES)
    _add_video(s2, assets["dst_mp4"], assets["dst_poster"])
    prs.save(path)
    return path


# --- package inspection (zip + lxml, independent of the code under test) ----------------------

class Pkg:
    def __init__(self, path):
        with zipfile.ZipFile(path) as zf:
            self.names = zf.namelist()
            self.bad_member = zf.testzip()
            self.blobs = {n: zf.read(n) for n in set(self.names)}
        ct = etree.fromstring(self.blobs["[Content_Types].xml"])
        self.defaults = {e.get("Extension").lower(): e.get("ContentType")
                         for e in ct.iter(f"{{{CT_NS}}}Default")}
        self.overrides = {e.get("PartName").lower(): e.get("ContentType")
                          for e in ct.iter(f"{{{CT_NS}}}Override")}

    def has(self, pn):
        return pn.lstrip("/") in self.blobs

    def blob(self, pn):
        return self.blobs[pn.lstrip("/")]

    def xml(self, pn):
        return etree.fromstring(self.blob(pn))

    def content_type(self, pn):
        ct = self.overrides.get(pn.lower())
        if ct is None:
            base = posixpath.basename(pn)  # not splitext: "/_rels/.rels" has extension "rels"
            ct = self.defaults.get(base.rpartition(".")[2].lower()) if "." in base else None
        return ct

    def rels(self, pn):
        """{rId: (type, target, external)} of source part pn ('/' = the package)."""
        d, f = posixpath.split(pn)
        name = posixpath.join(d, "_rels", f + ".rels").lstrip("/")
        if name not in self.blobs:
            return {}
        out = {}
        for r in etree.fromstring(self.blobs[name]).iter(f"{{{PR_NS}}}Relationship"):
            external = r.get("TargetMode") == "External"
            target = r.get("Target")
            if not external:
                target = posixpath.normpath(target if target.startswith("/")
                                            else posixpath.join(d, target))
            out[r.get("Id")] = (r.get("Type"), target, external)
        return out

    def all_rels(self):
        for name in self.blobs:
            d, f = posixpath.split("/" + name)
            if f.endswith(".rels") and posixpath.basename(d) == "_rels":
                src = posixpath.join(posixpath.dirname(d), f[:-len(".rels")])
                yield src, self.rels(src)

    def presentation(self):
        return next(t for typ, t, _ in self.rels("/").values() if typ == RT_OFFICE_DOC)

    def slides(self):
        pres = self.presentation()
        rels = self.rels(pres)
        return [rels[e.get(f"{{{R_NS}}}id")][1] for e in self.xml(pres).iter(f"{{{P_NS}}}sldId")]

    def reachable(self, pn):
        seen, todo = set(), [pn]
        while todo:
            cur = todo.pop()
            for _typ, target, external in self.rels(cur).values():
                if not external and target not in seen:
                    seen.add(target)
                    if self.has(target):
                        todo.append(target)
        return seen

    def clone_graph(self, slide_pn):
        """Parts below the slide that must be cloned per copy (charts, workbooks, diagram parts),
        and media parts (may be shared). Layout/notes/slide links are not followed."""
        cloned, media, todo = set(), set(), [slide_pn]
        while todo:
            cur = todo.pop()
            for typ, target, external in self.rels(cur).values():
                if external or typ in NOT_CLONED_RTS:
                    continue
                if typ in MEDIA_RTS:
                    media.add(target)
                elif target not in cloned:
                    cloned.add(target)
                    todo.append(target)
        return cloned, media

    def chart_of(self, slide_pn):
        rels = self.rels(slide_pn)
        refs = [e.get(f"{{{R_NS}}}id") for e in self.xml(slide_pn).iter(f"{{{C_NS}}}chart")]
        assert len(refs) == 1, f"{slide_pn}: expected one chart, got {len(refs)}"
        typ, target, _ = rels[refs[0]]
        assert typ == RT_CHART, f"{slide_pn}: c:chart r:id {refs[0]} has type {typ}"
        return target

    def source_slides(self):
        """Slides holding a copy of the source chart (identified by its series name)."""
        out = []
        for s in self.slides():
            if any(typ == RT_CHART and SRC_MARK in self.blob(t)
                   for typ, t, ext in self.rels(s).values() if not ext and self.has(t)):
                out.append(s)
        return out

    def chart_slides(self):
        return [s for s in self.slides()
                if any(typ == RT_CHART for typ, _t, _e in self.rels(s).values())]

    def video_of(self, slide_pn):
        rels = self.rels(slide_pn)
        for pic in self.xml(slide_pn).iter(f"{{{P_NS}}}pic"):
            vf = pic.find(f".//{{{A_NS}}}videoFile")
            if vf is None:
                continue
            media = pic.find(f".//{{{P14_NS}}}media")
            blip = pic.find(f".//{{{A_NS}}}blip")
            return {"video": rels[vf.get(f"{{{R_NS}}}link")],
                    "media": rels[media.get(f"{{{R_NS}}}embed")],
                    "poster": rels[blip.get(f"{{{R_NS}}}embed")]}
        raise AssertionError(f"{slide_pn}: no video picture")

    def diagram_of(self, slide_pn):
        rels = self.rels(slide_pn)
        ids = list(self.xml(slide_pn).iter(f"{{{DGM_NS}}}relIds"))
        assert len(ids) == 1, f"{slide_pn}: expected one dgm:relIds, got {len(ids)}"
        out = {}
        for key in DGM_ROLES:
            rid = ids[0].get(f"{{{R_NS}}}{key}")
            assert rid in rels, f"{slide_pn}: dgm:relIds r:{key}={rid} has no relationship"
            out[key] = rels[rid]
        ext = self.xml(out["dm"][1]).find(f".//{{{DSP_NS}}}dataModelExt")
        assert ext is not None and ext.get("relId") in rels, \
            f"{slide_pn}: dsp:dataModelExt relId does not resolve on the slide"
        out["dr"] = rels[ext.get("relId")]
        return out


def _unresolved_r_attrs(pkg, pn):
    """r:* attribute values in part pn that name no relationship of pn."""
    rels = pkg.rels(pn)
    bad = []
    for el in pkg.xml(pn).iter():
        for attr, val in el.attrib.items():
            if attr.startswith(f"{{{R_NS}}}") and val and val not in rels:
                bad.append(f"{etree.QName(el).localname}@{etree.QName(attr).localname}={val}")
    return bad


def _md5(path):
    return hashlib.md5(Path(path).read_bytes()).hexdigest()


def _check_fixture(path, with_diagram=True):
    """Guard: the fixture itself must be sound, so failures point at deckkit."""
    pkg = Pkg(path)
    s2 = pkg.slides()[1]
    assert pkg.has(pkg.chart_of(s2))
    pkg.video_of(s2)
    if with_diagram:
        dgm = pkg.diagram_of(s2)
        for key, (rt, ct) in DGM_ROLES.items():
            assert dgm[key][0] == rt and pkg.content_type(dgm[key][1]) == ct
        assert dgm["dr"][0] == RT_DGM_DRAWING and pkg.content_type(dgm["dr"][1]) == CT_DGM_DRAWING
        assert not _unresolved_r_attrs(pkg, dgm["dm"][1])
        assert not _unresolved_r_attrs(pkg, dgm["dr"][1])
    assert not _unresolved_r_attrs(pkg, s2)


def _apply(src, ops, out):
    from deckkit import apply as deck_apply  # ModuleNotFoundError until apply exists

    spec = Path(str(out) + ".spec.yaml")
    spec.write_text(yaml.safe_dump({"ops": ops}, sort_keys=False))
    inputs = [Path(src)] + [Path(op["from"]) for op in ops if "from" in op]
    before = {p: _md5(p) for p in inputs}
    rc = deck_apply.main([str(src), str(spec), "-o", str(out)])
    assert rc == 0, f"apply exited {rc} for ops {ops}"
    assert Path(out).is_file(), "apply returned 0 but wrote no output"
    assert {p: _md5(p) for p in inputs} == before, "an input deck was modified"
    return Path(out)


# --- scenarios --------------------------------------------------------------------------------

DUP = ["dup", "dup_twice"]
IMP = ["imp", "imp_twice", "imp_twice_runs"]
ALL = DUP + IMP
EXPECTED = {  # scenario -> (slide count, slides holding the source chart)
    "dup": (4, 2), "dup_twice": (5, 3), "imp": (3, 1), "imp_twice": (4, 2), "imp_twice_runs": (4, 2),
}


@pytest.fixture(scope="module")
def decks(tmp_path_factory):
    d = tmp_path_factory.mktemp("a13_decks")
    (d / "TEST_MOCK_src.mp4").write_bytes(SRC_MP4)
    (d / "TEST_MOCK_dst.mp4").write_bytes(DST_MP4)
    assets = {
        "src_mp4": d / "TEST_MOCK_src.mp4",
        "dst_mp4": d / "TEST_MOCK_dst.mp4",
        "src_poster": _png(d / "src_poster.png", (200, 30, 30)),
        "dst_poster": _png(d / "dst_poster.png", (30, 30, 200)),
        "dgm_png": _png(d / "dgm.png", (30, 160, 30)),
    }
    src = build_source(d / "TEST_MOCK_src.pptx", assets)
    src_plain = build_source(d / "TEST_MOCK_src_plain.pptx", assets, with_diagram=False)
    dst = build_dest(d / "TEST_MOCK_dst.pptx", assets)
    _check_fixture(src)
    _check_fixture(src_plain, with_diagram=False)
    _check_fixture(dst, with_diagram=False)
    blobs = {k: Path(v).read_bytes() for k, v in assets.items()}
    src_pkg = Pkg(src)
    blobs["src_xlsx"] = next(src_pkg.blob(t) for typ, t, _ in
                             src_pkg.rels(src_pkg.chart_of(src_pkg.slides()[1])).values()
                             if typ == RT_PACKAGE)
    return {"dir": d, "src": src, "src_plain": src_plain, "dst": dst, "blobs": blobs}


@pytest.fixture(scope="module")
def run(decks, tmp_path_factory):
    """run(name) -> output path; each scenario is applied once and cached (errors re-raised)."""
    out_dir = tmp_path_factory.mktemp("a13_out")
    cache = {}

    def make(name):
        src, dst = str(decks["src"]), decks["dst"]
        imp = {"op": "import", "from": src, "slides": "2", "at": 1}
        if name == "dup":
            return _apply(src, [{"op": "duplicate", "slide": 2}], out_dir / "dup.pptx")
        if name == "dup_twice":
            ops = [{"op": "duplicate", "slide": 2}, {"op": "duplicate", "slide": 2}]
            return _apply(src, ops, out_dir / "dup_twice.pptx")
        if name == "imp":
            return _apply(dst, [imp], out_dir / "imp.pptx")
        if name == "imp_twice":
            return _apply(dst, [imp, dict(imp)], out_dir / "imp_twice.pptx")
        if name == "imp_twice_runs":
            first = _apply(dst, [imp], out_dir / "imp_run1.pptx")
            return _apply(first, [dict(imp)], out_dir / "imp_twice_runs.pptx")
        raise KeyError(name)

    def get(name):
        if name not in cache:
            try:
                cache[name] = make(name)
            except BaseException as exc:  # noqa: BLE001 - re-raised in every test using it
                cache[name] = exc
        if isinstance(cache[name], BaseException):
            raise cache[name]
        return cache[name]

    return get


# --- A13 --------------------------------------------------------------------------------------

@pytest.mark.parametrize("scenario", ALL)
def test_a13_output_is_a_valid_package(run, scenario):
    out = run(scenario)
    pkg = Pkg(out)
    assert pkg.bad_member is None, f"corrupt zip member {pkg.bad_member}"
    assert len(pkg.names) == len(set(pkg.names)), "duplicate zip member names"
    lowered = [n.lower() for n in pkg.names]
    assert len(lowered) == len(set(lowered)), "partnames equal ignoring case"
    n_slides, n_copies = EXPECTED[scenario]
    assert len(Presentation(out).slides) == n_slides
    assert len(pkg.source_slides()) == n_copies
    slide_pns = pkg.slides()
    assert len(slide_pns) == len(set(slide_pns)), "two sldId entries point at one slide part"
    ids = [e.get("id") for e in pkg.xml(pkg.presentation()).iter(f"{{{P_NS}}}sldId")]
    assert len(ids) == len(set(ids)), f"duplicate p:sldId ids {ids}"


@pytest.mark.parametrize("scenario", ALL)
def test_a13_every_rel_target_exists(run, scenario):
    pkg = Pkg(run(scenario))
    missing = [(src, rid, target) for src, rels in pkg.all_rels()
               for rid, (_typ, target, external) in rels.items()
               if not external and not pkg.has(target)]
    assert not missing, f"dangling relationships: {missing}"


@pytest.mark.parametrize("scenario", ALL)
def test_a13_content_types_cover_every_part(run, scenario):
    pkg = Pkg(run(scenario))
    uncovered = [n for n in pkg.names
                 if n != "[Content_Types].xml" and not n.endswith("/")
                 and pkg.content_type("/" + n) is None]
    assert not uncovered, f"parts without Default/Override content type: {uncovered}"


@pytest.mark.parametrize("scenario", ALL)
def test_a13_every_part_reachable_from_copy_exists(run, scenario):
    pkg = Pkg(run(scenario))
    for slide in pkg.source_slides():
        missing = sorted(p for p in pkg.reachable(slide) if not pkg.has(p))
        assert not missing, f"{slide}: reachable parts missing: {missing}"
        chart = pkg.chart_of(slide)
        dgm = pkg.diagram_of(slide)
        for pn in (slide, chart, dgm["dm"][1], dgm["dr"][1]):
            bad = _unresolved_r_attrs(pkg, pn)
            assert not bad, f"{pn}: r:* references without a relationship: {bad}"


@pytest.mark.parametrize("scenario", ALL)
def test_a13_cloned_chart_and_diagram_parts_are_new(run, scenario):
    pkg = Pkg(run(scenario))
    graphs = {s: pkg.clone_graph(s)[0] for s in pkg.chart_slides()}
    expected_cts = sorted([CT_CHART, CT_DGM_DATA, CT_DGM_LAYOUT, CT_DGM_STYLE, CT_DGM_COLORS,
                           CT_DGM_DRAWING, "xlsx"])
    for slide in pkg.source_slides():
        cts = sorted("xlsx" if p.lower().endswith(".xlsx") else pkg.content_type(p)
                     for p in graphs[slide])
        assert cts == expected_cts, f"{slide}: cloned part set {sorted(graphs[slide])}"
    for a, b in combinations(graphs, 2):
        shared = graphs[a] & graphs[b]
        assert not shared, f"{a} and {b} share chart/diagram parts {sorted(shared)}"


@pytest.mark.parametrize("scenario", ALL)
def test_a13_embedded_workbook_cloned_and_external_data_resolves(run, decks, scenario):
    pkg = Pkg(run(scenario))
    workbooks = []
    for slide in pkg.source_slides():
        chart = pkg.chart_of(slide)
        ext = pkg.xml(chart).find(f"{{{C_NS}}}externalData")
        assert ext is not None, f"{chart}: c:externalData missing"
        rels = pkg.rels(chart)
        rid = ext.get(f"{{{R_NS}}}id")
        assert rid in rels, f"{chart}: c:externalData r:id={rid} does not resolve"
        typ, target, external = rels[rid]
        assert typ == RT_PACKAGE and not external, f"{chart}: externalData rel {rels[rid]}"
        assert pkg.has(target), f"{chart}: workbook {target} missing"
        assert pkg.blob(target) == decks["blobs"]["src_xlsx"], f"{target}: workbook bytes differ"
        workbooks.append(target)
    assert len(workbooks) == len(set(workbooks)), f"copies share a workbook: {workbooks}"


@pytest.mark.parametrize("scenario", ALL)
def test_a13_chart_series_values_equal_source(run, scenario):
    out = run(scenario)
    pkg = Pkg(out)
    copies = set(pkg.source_slides())
    seen = 0
    for slide in Presentation(out).slides:
        pn = str(slide.part.partname)
        charts = [sh.chart for sh in slide.shapes if sh.has_chart]
        if not charts:
            continue
        plot = charts[0].plots[0]
        series = tuple((s.name, tuple(s.values)) for s in plot.series)
        assert tuple(plot.categories) == CATS, f"{pn}: categories {tuple(plot.categories)}"
        if pn in copies:
            assert series == SRC_SERIES, f"{pn}: copied chart reads {series}"
            seen += 1
        else:
            assert series == DST_SERIES, f"{pn}: destination's own chart changed to {series}"
    assert seen == EXPECTED[scenario][1]


@pytest.mark.parametrize("scenario", ALL)
def test_a13_diagram_parts_cloned_with_types_and_chained_rels(run, decks, scenario):
    pkg = Pkg(run(scenario))
    for slide in pkg.source_slides():
        dgm = pkg.diagram_of(slide)
        for key, (rt, ct) in DGM_ROLES.items():
            typ, target, _ = dgm[key]
            assert typ == rt, f"{slide}: r:{key} has relationship type {typ}"
            assert pkg.content_type(target) == ct, f"{target}: content type {pkg.content_type(target)}"
        typ, drawing, _ = dgm["dr"]
        assert typ == RT_DGM_DRAWING, f"{slide}: dataModelExt relId has type {typ}"
        assert pkg.content_type(drawing) == CT_DGM_DRAWING
        for pn in (dgm["dm"][1], drawing):
            images = [t for typ, t, ext in pkg.rels(pn).values() if typ == RT_IMAGE and not ext]
            assert len(images) == 1, f"{pn}: chained image rel lost ({pkg.rels(pn)})"
            assert pkg.has(images[0]) and pkg.blob(images[0]) == decks["blobs"]["dgm_png"]


@pytest.mark.parametrize("scenario", ALL)
def test_a13_media_byte_equal(run, decks, scenario):
    pkg = Pkg(run(scenario))
    blobs = decks["blobs"]
    for slide in pkg.source_slides():
        v = pkg.video_of(slide)
        assert v["video"][0] == RT_VIDEO and v["media"][0] == RT_MEDIA
        for key in ("video", "media"):
            assert not v[key][2] and pkg.has(v[key][1]), f"{slide}: {key} rel {v[key]}"
            assert pkg.blob(v[key][1]) == blobs["src_mp4"], f"{slide}: {key} bytes differ"
        assert pkg.content_type(v["video"][1]) == "video/mp4"
        assert pkg.blob(v["poster"][1]) == blobs["src_poster"], f"{slide}: poster bytes differ"
    if scenario in IMP:
        own = [s for s in pkg.chart_slides() if s not in pkg.source_slides()]
        assert len(own) == 1
        v = pkg.video_of(own[0])
        assert pkg.blob(v["video"][1]) == blobs["dst_mp4"], "destination's own video overwritten"
        assert pkg.blob(v["poster"][1]) == blobs["dst_poster"], "destination's own poster overwritten"


@pytest.mark.parametrize("scenario", ["imp_twice", "imp_twice_runs"])
def test_a13_media_deduplicated_when_same_slide_imported_twice(run, decks, scenario):
    pkg = Pkg(run(scenario))
    copies = pkg.source_slides()
    assert len(copies) == 2
    for key in ("video", "media", "poster"):
        targets = {pkg.video_of(s)[key][1] for s in copies}
        assert len(targets) == 1, f"{key} not deduplicated: {sorted(targets)}"
    for name in ("src_mp4", "src_poster", "dgm_png"):
        holders = [n for n, b in pkg.blobs.items() if b == decks["blobs"][name]]
        assert len(holders) == 1, f"{name} stored {len(holders)} times: {holders}"


# --- A13h [heavy] -----------------------------------------------------------------------------

def _powerpoint_installed():
    if sys.platform == "darwin":
        return Path("/Applications/Microsoft PowerPoint.app").exists()
    if sys.platform.startswith("win"):
        roots = [os.environ.get(k, "") for k in ("ProgramFiles", "ProgramFiles(x86)")]
        return any(Path(r, "Microsoft Office", "root", v, "POWERPNT.EXE").exists()
                   for r in roots if r for v in ("Office16", "Office15"))
    return False


heavy_gate = pytest.mark.skipif(
    not (os.environ.get("DECKKIT_REAL_DECK") and _powerpoint_installed()),
    reason="A13h needs env DECKKIT_REAL_DECK and Microsoft PowerPoint")


def _render_in_powerpoint(pptx, outdir):
    import pymupdf
    from deckkit import render

    rc = render.main([str(pptx), "-o", str(outdir), "--engine", "powerpoint"])
    assert rc == 0, f"PowerPoint render exited {rc} (repair prompt or open failure?)"
    pdf = Path(outdir) / f"{Path(pptx).stem}.pdf"
    assert pdf.is_file(), f"no {pdf.name} in {sorted(p.name for p in Path(outdir).iterdir())}"
    with pymupdf.open(pdf) as doc:
        pages = doc.page_count
    assert pages == len(Presentation(pptx).slides)


def _has_chart(shapes):
    for sh in shapes:
        if getattr(sh, "has_chart", False) and sh.has_chart:
            return True
        if hasattr(sh, "shapes") and _has_chart(sh.shapes):
            return True
    return False


@pytest.mark.heavy
@heavy_gate
def test_a13h_real_chart_slide_import_renders_in_powerpoint(tmp_path):
    real = Path(os.environ["DECKKIT_REAL_DECK"])
    assert real.is_file(), f"DECKKIT_REAL_DECK={real} does not exist"
    rp = Presentation(real)
    nums = [i for i, s in enumerate(rp.slides, 1) if _has_chart(s.shapes)]
    assert nums, f"{real.name} has no slide with a chart"
    dst = Presentation()
    dst.slide_width, dst.slide_height = rp.slide_width, rp.slide_height
    dst.slides.add_slide(dst.slide_layouts[5]).shapes.title.text = "TEST_MOCK host"
    dst_path = tmp_path / "TEST_MOCK_host.pptx"
    dst.save(dst_path)
    out = _apply(dst_path, [{"op": "import", "from": str(real), "slides": str(nums[0]), "at": 1}],
                 tmp_path / "TEST_MOCK_real_import.pptx")
    pkg = Pkg(out)
    assert len(pkg.slides()) == 2
    assert not [t for _s, rels in pkg.all_rels() for _t, t, ext in rels.values()
                if not ext and not pkg.has(t)]
    _render_in_powerpoint(out, tmp_path / "render")


@pytest.mark.heavy
@heavy_gate
@pytest.mark.parametrize("op", ["duplicate", "import"])
def test_a13h_chart_video_copies_render_in_powerpoint(decks, tmp_path, op):
    plain = str(decks["src_plain"])
    if op == "duplicate":
        out = _apply(plain, [{"op": "duplicate", "slide": 2}], tmp_path / "TEST_MOCK_dup.pptx")
    else:
        imp = {"op": "import", "from": plain, "slides": "2", "at": 1}
        out = _apply(decks["dst"], [imp, dict(imp)], tmp_path / "TEST_MOCK_imp.pptx")
    _render_in_powerpoint(out, tmp_path / "render")
