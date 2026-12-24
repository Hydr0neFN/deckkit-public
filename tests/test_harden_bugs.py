"""Hardening: confirmed bugs H1, H3, H4 (.handoffs/HARDEN-draft.md). H2 is deliberately not covered."""
import posixpath
import uuid
import zipfile
from collections import Counter
from pathlib import Path

import pytest
from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.opc.package import Part
from pptx.opc.packuri import PackURI
from pptx.util import Inches

from conftest import (LAYOUT_TITLE_ONLY, NS, add_basic_slide, add_textbox, build_basic_deck,
                      check_package, md5_file, new_prs, set_notes, set_title, shape_by_name,
                      write_spec, write_yaml)
from test_harden_common import (ASVG, EXC, P14, RT_IMAGE, SECTION_EXT_URI, SVG_EXT_URI, TRACEBACK,
                                assert_clean_exit, dangling_rel_deck, duplicate_member_deck)
from test_harden_common import cli  # noqa: F401 - pytest fixture

R_NS = NS["r"]
SVG_BYTES = (b'<svg xmlns="http://www.w3.org/2000/svg" width="300" height="300">'
             b'<rect width="300" height="300" fill="#00ff00"/></svg>')


# --------------------------------------------------------------------------- package helpers

def rels_of(z, part):
    """{rId: (type, resolved target or None if external)} for a part name inside zip z."""
    d, base = posixpath.split(part)
    rels_name = posixpath.join(d, "_rels", base + ".rels")
    if rels_name not in z.namelist():
        return {}
    out = {}
    for rel in etree.fromstring(z.read(rels_name)).findall("pr:Relationship", NS):
        tgt = rel.get("Target")
        if rel.get("TargetMode") == "External":
            full = None
        elif tgt.startswith("/"):
            full = tgt.lstrip("/")
        else:
            full = posixpath.normpath(posixpath.join(d, tgt))
        out[rel.get("Id")] = (rel.get("Type"), full)
    return out


def r_attr_values(xml):
    root = etree.fromstring(xml)
    return {v for el in root.iter() for k, v in el.attrib.items() if k.startswith(f"{{{R_NS}}}")}


def svg_leftovers(path):
    """svg members nothing points to, and rels to an svg whose rId the part's XML never uses."""
    problems = []
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        targeted = set()
        for part in names:
            if part.endswith(".rels") or not part.endswith(".xml"):
                continue
            used = r_attr_values(z.read(part))
            for rid, (_, tgt) in rels_of(z, part).items():
                if tgt and tgt.endswith(".svg"):
                    targeted.add(tgt)
                    if rid not in used:
                        problems.append(f"{part}: rel {rid} -> {tgt} not used in XML")
        problems += [f"unreferenced member {n}" for n in names
                     if n.endswith(".svg") and n not in targeted]
    return problems


def svg_blips(slide):
    return slide.shapes._spTree.findall(f".//{{{ASVG}}}svgBlip")


def make_image(path, fmt, size=(300, 200), color=(220, 20, 20)):
    Image.new("RGB", size, color).save(path, format=fmt)
    return Path(path)


# --------------------------------------------------------------------------- H1 svgBlip

def add_svg_fallback_pic(slide, png, svg_part, name):
    """Picture with a PNG blip plus an asvg:svgBlip extension (the form PowerPoint writes)."""
    pic = slide.shapes.add_picture(str(png), Inches(6.5), Inches(1.8), width=Inches(2.5))
    pic.name = name
    rid = slide.part.relate_to(svg_part, RT_IMAGE)
    blip = pic._element.blipFill.find(f"{{{NS['a']}}}blip")
    blip.append(etree.fromstring(
        f'<a:extLst xmlns:a="{NS["a"]}" xmlns:r="{R_NS}"><a:ext uri="{SVG_EXT_URI}">'
        f'<asvg:svgBlip xmlns:asvg="{ASVG}" r:embed="{rid}"/></a:ext></a:extLst>'))
    return pic


def svg_fallback_deck(path, png, shared=False):
    """3 basic slides; slide 2 'Pic' has an svgBlip. shared: slide 3 'Pic3' uses the same svg."""
    prs = new_prs()
    for k in range(1, 4):
        add_basic_slide(prs, k)
    svg_part = Part(PackURI("/ppt/media/imageTEST_MOCK_1.svg"), "image/svg+xml",
                    prs.slides[1].part.package, SVG_BYTES)
    add_svg_fallback_pic(prs.slides[1], png, svg_part, "Pic")
    if shared:
        add_svg_fallback_pic(prs.slides[2], png, svg_part, "Pic3")
    prs.save(str(path))
    check_package(path)
    assert not svg_leftovers(path), "fixture problem"
    return Path(path)


@pytest.fixture
def svg_deck(tmp_path):
    png = make_image(tmp_path / "blue.png", "PNG", color=(0, 0, 255))
    return svg_fallback_deck(tmp_path / "svgfb.pptx", png)


@pytest.mark.parametrize("fmt,ext", [("PNG", "png"), ("JPEG", "jpg"), ("GIF", "gif")])
def test_H1_image_replace_drops_svg_blip(cli, tmp_path, svg_deck, fmt, ext):
    """H1: replacing a picture that carries an svgBlip leaves no svgBlip and no stray .svg, G4 holds."""
    new = make_image(tmp_path / f"red.{ext}", fmt)
    out = tmp_path / "out.pptx"
    spec = write_spec(tmp_path / "spec.yaml",
                      [{"op": "image", "slide": 2, "shape": "Pic", "path": str(new)}])
    r = cli("apply", svg_deck, spec, "-o", out)
    assert_clean_exit(r, allowed=(0,))
    check_package(out)
    slide = Presentation(str(out)).slides[1]
    pic = shape_by_name(slide, "Pic")
    assert pic.image.blob == new.read_bytes()
    assert not svg_blips(slide), "picture still carries an asvg:svgBlip (old SVG would show)"
    assert not svg_leftovers(out)


def test_H1_shared_svg_kept_for_other_picture(cli, tmp_path):
    """H1: an svg also used by another slide's picture stays referenced and resolvable there."""
    png = make_image(tmp_path / "blue.png", "PNG", color=(0, 0, 255))
    src = svg_fallback_deck(tmp_path / "shared.pptx", png, shared=True)
    new = make_image(tmp_path / "red.png", "PNG")
    out = tmp_path / "out.pptx"
    spec = write_spec(tmp_path / "spec.yaml",
                      [{"op": "image", "slide": 2, "shape": "Pic", "path": str(new)}])
    r = cli("apply", src, spec, "-o", out)
    assert_clean_exit(r, allowed=(0,))
    check_package(out)
    prs = Presentation(str(out))
    assert not svg_blips(prs.slides[1])
    other = svg_blips(prs.slides[2])
    assert len(other) == 1
    rid = other[0].get(f"{{{R_NS}}}embed")
    with zipfile.ZipFile(out) as z:
        part = prs.slides[2].part.partname.lstrip("/")
        typ, tgt = rels_of(z, part)[rid]
        assert tgt in z.namelist() and z.read(tgt) == SVG_BYTES
    assert not svg_leftovers(out)


def test_H1_svg_as_new_image_still_refused(cli, tmp_path, svg_deck):
    """H1: an .svg file as the replacement image stays refused (nonzero, no output)."""
    new = tmp_path / "new.svg"
    new.write_bytes(SVG_BYTES)
    outdir = tmp_path / "o"
    outdir.mkdir()
    spec = write_spec(tmp_path / "spec.yaml",
                      [{"op": "image", "slide": 2, "shape": "Pic", "path": str(new)}])
    before = md5_file(svg_deck)
    r = cli("apply", svg_deck, spec, "-o", outdir / "out.pptx")
    assert_clean_exit(r, allowed=(1, 2))
    assert list(outdir.iterdir()) == []
    assert md5_file(svg_deck) == before


# --------------------------------------------------------------------------- H3 writers refuse bad packages

DEFECTS = {"dangling_rel": dangling_rel_deck, "duplicate_member": duplicate_member_deck}


def _writer_argv(writer, tmp_path, bad, outdir):
    out = outdir / "out.pptx"
    if writer == "apply_set_text":
        spec = write_spec(tmp_path / "spec.yaml",
                          [{"op": "set_text", "slide": 1, "shape": "title", "text": "Changed"}])
        return ["apply", bad, spec, "-o", out]
    if writer == "apply_duplicate":
        spec = write_spec(tmp_path / "spec.yaml", [{"op": "duplicate", "slide": 2}])
        return ["apply", bad, spec, "-o", out]
    if writer == "animate":
        title_id = Presentation(str(bad)).slides[0].shapes.title.shape_id
        plan = write_yaml(tmp_path / "plan.yaml",
                          {"slides": {1: {"builds": [{"shapes": [title_id]}]}}})
        return ["animate", bad, plan, "-o", out]
    if writer == "import":
        dst = build_basic_deck(tmp_path / "dst.pptx", n=2)
        spec = write_spec(tmp_path / "spec.yaml",
                          [{"op": "import", "from": str(bad), "slides": "2", "at": 1}])
        return ["apply", dst, spec, "-o", out]
    raise KeyError(writer)


@pytest.mark.parametrize("defect", sorted(DEFECTS))
@pytest.mark.parametrize("writer", ["apply_set_text", "apply_duplicate", "animate", "import"])
def test_H3_writer_never_saves_broken_package(cli, tmp_path, writer, defect):
    """H3: a writer either saves a clean package (G4) or refuses: exit nonzero and no -o file."""
    bad = DEFECTS[defect](tmp_path / f"bad_{defect}.pptx", tmp_path)
    outdir = tmp_path / "outdir"
    outdir.mkdir()
    before = md5_file(bad)
    r = cli(*_writer_argv(writer, tmp_path, bad, outdir))
    assert r.rc != EXC, r.err[-2000:]
    assert TRACEBACK not in r.err, r.err[-2000:]
    out = outdir / "out.pptx"
    if r.rc == 0:
        assert out.exists(), r
        check_package(out)
    else:
        assert not out.exists(), f"rc={r.rc} but {out} was written"
        assert list(outdir.iterdir()) == [], "partial/temp file left next to -o"
    assert md5_file(bad) == before


# --------------------------------------------------------------------------- H4 sections

def _sld_ids(prs):
    return [int(s.get("id")) for s in prs.part._element.sldIdLst]


def add_sections(prs, groups):
    """groups: [(name, [slide numbers])] -> p14:sectionLst in presentation.xml."""
    ids = _sld_ids(prs)
    sections = "".join(
        f'<p14:section name="{name}" id="{{{str(uuid.UUID(int=i + 1)).upper()}}}"><p14:sldIdLst>'
        + "".join(f'<p14:sldId id="{ids[n - 1]}"/>' for n in nums)
        + "</p14:sldIdLst></p14:section>"
        for i, (name, nums) in enumerate(groups))
    ext = etree.fromstring(f'<p:ext xmlns:p="{NS["p"]}" uri="{SECTION_EXT_URI}">'
                           f'<p14:sectionLst xmlns:p14="{P14}">{sections}</p14:sectionLst></p:ext>')
    root = prs.part._element
    ext_lst = root.find("p:extLst", NS)
    if ext_lst is None:
        ext_lst = etree.SubElement(root, f"{{{NS['p']}}}extLst")
    ext_lst.insert(0, ext)


def section_deck(path, n=5, groups=(("TEST_MOCK A", [1, 2]), ("TEST_MOCK B", [3, 4, 5]))):
    prs = new_prs()
    for k in range(1, n + 1):
        add_basic_slide(prs, k)
    add_sections(prs, groups)
    prs.save(str(path))
    return Path(path)


def sections_of(path):
    """(sldId order, {section name: [sldId,...]})"""
    with zipfile.ZipFile(path) as z:
        root = etree.fromstring(z.read("ppt/presentation.xml"))
    order = [int(s.get("id")) for s in root.find("p:sldIdLst", NS)]
    secs = {}
    for sec in root.iter(f"{{{P14}}}section"):
        secs[sec.get("name")] = [int(s.get("id")) for s in sec.iter(f"{{{P14}}}sldId")]
    return order, secs


def assert_sections_consistent(path):
    order, secs = sections_of(path)
    assert secs, "sectionLst was dropped"
    listed = [i for ids in secs.values() for i in ids]
    missing = set(listed) - set(order)
    assert not missing, f"section lists sldIds that do not exist: {sorted(missing)}"
    dup = [i for i, c in Counter(listed).items() if c > 1]
    assert not dup, f"sldIds listed in more than one place: {dup}"
    unlisted = [i for i in order if i not in listed]
    assert not unlisted, f"slides in no section: {unlisted}"
    return order, secs


def section_name_of(secs, sld_id):
    return next(name for name, ids in secs.items() if sld_id in ids)


def titles(path):
    return [s.shapes.title.text if s.shapes.title is not None else None
            for s in Presentation(str(path)).slides]


def _apply(cli, tmp_path, src, ops, name="out.pptx"):
    out = tmp_path / name
    r = cli("apply", src, write_spec(tmp_path / f"{name}.yaml", ops), "-o", out)
    assert_clean_exit(r, allowed=(0,))
    check_package(out)
    return out


def test_H4_fixture_sections_are_consistent(tmp_path):
    """H4 (fixture sanity): the section fixture itself satisfies the invariant."""
    assert_sections_consistent(section_deck(tmp_path / "in.pptx"))


@pytest.mark.parametrize("ops", [
    [{"op": "delete", "slides": [2]}],
    [{"op": "delete", "slides": [3, 4, 5]}],
    [{"op": "order", "keep": [3, 1, 5]}],
    [{"op": "order", "keep": [5, 4, 3, 2, 1]}],
    [{"op": "duplicate", "slide": 4}],
    [{"op": "add_slide", "layout": "Title Only", "after": 5, "title": "TEST_MOCK added"}],
], ids=["delete_one", "delete_section", "order_drop", "order_reverse", "duplicate", "add_slide"])
def test_H4_sections_consistent_after_op(cli, tmp_path, ops):
    """H4: every sldId in the sectionLst exists and every slide is listed exactly once."""
    src = section_deck(tmp_path / "in.pptx")
    out = _apply(cli, tmp_path, src, ops)
    order, secs = assert_sections_consistent(out)
    assert len(order) == len(Presentation(str(out)).slides)


def test_H4_sections_consistent_after_import(cli, tmp_path):
    """H4: import into a sectioned deck keeps the sectionLst consistent."""
    src = section_deck(tmp_path / "in.pptx")
    other = _import_source(tmp_path / "other.pptx")
    out = _apply(cli, tmp_path, src, [{"op": "import", "from": str(other), "slides": "2", "at": 3}])
    assert_sections_consistent(out)


def _import_source(path):
    prs = new_prs()
    s0 = prs.slides.add_slide(prs.slide_layouts[LAYOUT_TITLE_ONLY])
    set_title(s0, "Source first")
    s = prs.slides.add_slide(prs.slide_layouts[LAYOUT_TITLE_ONLY])
    set_title(s, "TEST_MOCK Imported")
    add_textbox(s, 0.5, 1.8, 5, 2, ["imported body"], name="ImpBody")
    set_notes(s, "Imported notes")
    prs.save(str(path))
    return Path(path)


def _assert_joins_previous(out, new_pos):
    """new_pos: 0-based position of the inserted slide; it must share the previous slide's section."""
    order, secs = assert_sections_consistent(out)
    assert new_pos >= 1
    assert section_name_of(secs, order[new_pos]) == section_name_of(secs, order[new_pos - 1]), secs


@pytest.mark.parametrize("after,expect_section", [(2, "TEST_MOCK A"), (5, "TEST_MOCK B"),
                                                  (1, "TEST_MOCK A")])
def test_H4_duplicate_joins_section_of_slide_before(cli, tmp_path, after, expect_section):
    """H4: a duplicated slide joins the section of the slide it was inserted after."""
    src = section_deck(tmp_path / "in.pptx")
    out = _apply(cli, tmp_path, src, [{"op": "duplicate", "slide": 3, "after": after}])
    t = titles(out)
    assert t[after] == "Slide 3 title3word", t
    _assert_joins_previous(out, after)
    order, secs = sections_of(out)
    assert section_name_of(secs, order[after]) == expect_section


@pytest.mark.parametrize("after,expect_section", [(2, "TEST_MOCK A"), (3, "TEST_MOCK B")])
def test_H4_add_slide_joins_section_of_slide_before(cli, tmp_path, after, expect_section):
    """H4: add_slide joins the section of the slide it was inserted after."""
    src = section_deck(tmp_path / "in.pptx")
    out = _apply(cli, tmp_path, src, [{"op": "add_slide", "layout": "Title Only", "after": after,
                                       "title": "TEST_MOCK added"}])
    t = titles(out)
    assert t[after] == "TEST_MOCK added", t
    _assert_joins_previous(out, after)
    order, secs = sections_of(out)
    assert section_name_of(secs, order[after]) == expect_section


@pytest.mark.parametrize("at", [2, 3, 5])
def test_H4_import_joins_section_of_slide_before(cli, tmp_path, at):
    """H4: an imported slide joins the section of the slide it was inserted after."""
    src = section_deck(tmp_path / "in.pptx")
    other = _import_source(tmp_path / "other.pptx")
    out = _apply(cli, tmp_path, src, [{"op": "import", "from": str(other), "slides": "2",
                                       "at": at}])
    pos = titles(out).index("TEST_MOCK Imported")
    _assert_joins_previous(out, pos)


def test_H4_multiple_ops_keep_sections_consistent(cli, tmp_path):
    """H4: a chain of section-affecting ops in one spec still leaves a consistent sectionLst."""
    src = section_deck(tmp_path / "in.pptx")
    other = _import_source(tmp_path / "other.pptx")
    out = _apply(cli, tmp_path, src, [
        {"op": "duplicate", "slide": 1, "after": 2},
        {"op": "delete", "slides": [4]},
        {"op": "import", "from": str(other), "slides": "2", "at": 4},
        {"op": "add_slide", "layout": "Title Only", "after": 1, "title": "TEST_MOCK added"},
        {"op": "order", "keep": [1, 2, 3, 4, 5, 6]},
    ])
    assert_sections_consistent(out)
