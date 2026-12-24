"""Regression tests for the slice A critic round 1 findings (7 items + package data).

Fixtures are built in tmp_path (python-pptx + zipfile/lxml surgery); no PowerPoint.
  1 notes-backref vs PowerPoint's own notes hyperlinks     5 --xsd buSzPct override
  2 delete drops links held by notes / SmartArt / chart    6 clear messages for known errors
  3 central-directory lie (real inflated size)             7 no zipfile "Duplicate name" warning
  4 number-invalid only on numeric attributes              + pyproject package-data
"""
import os
import struct
import sys
import zipfile
from pathlib import Path

import pytest
from lxml import etree
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.opc.package import Part
from pptx.opc.packuri import PackURI
from pptx.util import Inches

from conftest import NS, build_basic_deck, write_spec
from test_harden2_common import cli, rewrite_zip, xml_edit  # noqa: F401
from test_harden_common import cli_proc, duplicate_member_deck

A = NS["a"]
R = NS["r"]
P = NS["p"]
JUMP = "ppaction://hlinksldjump"
MiB = 1 << 20


def _link(rid, tag="hlinkClick", extra=""):
    return etree.fromstring(f'<a:{tag} xmlns:a="{A}" xmlns:r="{R}" r:id="{rid}" action="{JUMP}"{extra}/>')


def build_links_deck(path, notes=False, layout=False, smartart=False, chart=False, shape=False):
    """4 slides; the chosen kinds of part hold a hyperlink to slide 3."""
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    slides = []
    for i in range(4):
        s = prs.slides.add_slide(prs.slide_layouts[5])
        s.shapes.title.text = f"TEST_MOCK slide {i + 1}"
        slides.append(s)
    s1, s3 = slides[0], slides[2]
    if shape:
        rid = s1.part.relate_to(s3.part, RT.SLIDE)
        tb = s1.shapes.add_textbox(Inches(1), Inches(2), Inches(4), Inches(1))
        tb.text_frame.text = "go to 3"
        tb._element.find(f".//{{{P}}}cNvPr").append(_link(rid))
    if notes:
        ns = s1.notes_slide
        ns.notes_text_frame.text = "see slide 3"
        nrid = ns.part.relate_to(s3.part, RT.SLIDE)
        ns.notes_text_frame.paragraphs[0].runs[0]._r.get_or_add_rPr().append(_link(nrid))
    if layout:
        lo = prs.slide_layouts[5]
        lrid = lo.part.relate_to(s3.part, RT.SLIDE)
        lo.shapes._spTree.append(etree.fromstring(
            f'<p:sp xmlns:p="{P}" xmlns:a="{A}" xmlns:r="{R}"><p:nvSpPr><p:cNvPr id="90" name="Jump3">'
            f'<a:hlinkClick r:id="{lrid}" action="{JUMP}"/></p:cNvPr><p:cNvSpPr txBox="1"/>'
            f'<p:nvPr userDrawn="1"/></p:nvSpPr><p:spPr><a:xfrm><a:off x="9144000" y="5943600"/>'
            f'<a:ext cx="1828800" cy="457200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
            f'</p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/>'
            f'<a:t>jump 3</a:t></a:r></a:p></p:txBody></p:sp>'))
    if smartart:  # a part python-pptx holds as bytes, reached from slide 2
        data = Part(PackURI("/ppt/diagrams/data1.xml"),
                    "application/vnd.openxmlformats-officedocument.drawingml.diagramData+xml",
                    prs.part.package, b"")
        drid = data.relate_to(s3.part, RT.SLIDE)
        data._blob = (f'<dgm:dataModel xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram"'
                      f' xmlns:a="{A}" xmlns:r="{R}"><dgm:ptLst><dgm:pt modelId="1"><dgm:t><a:bodyPr/>'
                      f'<a:p><a:r><a:rPr lang="en-US"><a:hlinkClick r:id="{drid}" action="{JUMP}"/></a:rPr>'
                      f'<a:t>x</a:t></a:r></a:p></dgm:t></dgm:pt></dgm:ptLst></dgm:dataModel>').encode()
        slides[1].part.relate_to(data, RT.DIAGRAM_DATA)
    if chart:  # drill link inside a chart part, reached from slide 2
        cd = CategoryChartData()
        cd.categories = ["a", "b"]
        cd.add_series("s", (1, 2))
        gf = slides[1].shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1), Inches(2),
                                        Inches(4), Inches(3), cd)
        gf.chart.has_title = True
        gf.chart.chart_title.text_frame.text = "T"
        crid = gf.chart.part.relate_to(s3.part, RT.SLIDE)
        gf.chart.chart_title.text_frame.paragraphs[0].runs[0]._r.get_or_add_rPr().append(_link(crid))
    prs.save(str(path))
    return Path(path)


def stray_slide_rels(path):
    """[(rels part, rId)] of slide relationships that are links: every one except the presentation's
    own slide list and a notes page's back-reference to the slide that owns it."""
    import posixpath
    with zipfile.ZipFile(path) as z:
        rels = {n: list(etree.fromstring(z.read(n))) for n in z.namelist() if n.endswith(".rels")}
    owner = {}  # notes page -> slide that points at it
    for n, lst in rels.items():
        for rel in lst:
            if rel.get("Type", "").endswith("/notesSlide"):
                owner[posixpath.normpath(posixpath.join(posixpath.dirname(posixpath.dirname(n)),
                                                        rel.get("Target")))] = \
                    posixpath.join(posixpath.dirname(posixpath.dirname(n)),
                                   posixpath.basename(n)[:-5])
    hits = []
    for n, lst in rels.items():
        part = posixpath.join(posixpath.dirname(posixpath.dirname(n)), posixpath.basename(n)[:-5])
        if part == "ppt/presentation.xml":
            continue
        for rel in lst:
            if rel.get("Type", "").endswith("/slide"):
                tgt = posixpath.normpath(posixpath.join(posixpath.dirname(part), rel.get("Target")))
                if owner.get(part) != tgt:
                    hits.append((n, rel.get("Id")))
    return hits


def count_links(path):
    n = 0
    with zipfile.ZipFile(path) as z:
        for name in z.namelist():
            if name.endswith(".xml") and "/_rels/" not in name:
                n += z.read(name).count(b"hlinksldjump")
    return n


# --------------------------------------------------------------------------- 1 notes backref

def test_r1_1_notes_hyperlink_is_not_a_backref_finding(cli, tmp_path):
    """PowerPoint writes slide hyperlinks into notes pages (slide rel used by a:hlinkClick):
    check stays ok and apply is not blocked."""
    src = build_links_deck(tmp_path / "in.pptx", notes=True)
    assert count_links(src) == 1
    r = cli("check", src)
    assert r.rc == 0 and r.out.strip() == "ok", r
    spec = write_spec(tmp_path / "s.yaml", [{"op": "set_text", "slide": 2, "shape": "title", "text": "X"}])
    r = cli("apply", src, spec, "-o", tmp_path / "out.pptx")
    assert r.rc == 0, r
    assert count_links(tmp_path / "out.pptx") == 1  # a plain edit keeps the link


def test_r1_1_wrong_backref_is_still_a_finding(cli, tmp_path):
    src = build_links_deck(tmp_path / "in.pptx", notes=True)
    bad = rewrite_zip(src, tmp_path / "bad.pptx", edit={
        "ppt/notesSlides/_rels/notesSlide1.xml.rels":
            lambda d: d.replace(b'Target="../slides/slide1.xml"', b'Target="../slides/slide2.xml"')})
    r = cli("check", bad, "--json")
    assert r.rc == 1 and "notes-backref" in r.out, r


# --------------------------------------------------------------------------- 2 delete drops links

@pytest.mark.parametrize("kind", ["shape", "notes", "layout", "smartart", "chart"])
def test_r1_2_delete_drops_links_held_anywhere(cli, tmp_path, kind):
    src = build_links_deck(tmp_path / "in.pptx", **{kind: True})
    assert stray_slide_rels(src) and count_links(src) == 1
    spec = write_spec(tmp_path / "s.yaml", [{"op": "delete", "slides": [3]}])
    out = tmp_path / "out.pptx"
    r = cli("apply", src, spec, "-o", out)
    assert r.rc == 0, r
    assert stray_slide_rels(out) == [] and count_links(out) == 0
    assert "link to a removed slide dropped" in r.err
    c = cli("check", out)
    assert c.rc == 0, c
    assert len(Presentation(str(out)).slides) == 3


def test_r1_2_notes_warning_names_slide_and_shape(cli, tmp_path):
    src = build_links_deck(tmp_path / "in.pptx", notes=True)
    spec = write_spec(tmp_path / "s.yaml", [{"op": "delete", "slides": [3]}])
    r = cli("apply", src, spec, "-o", tmp_path / "out.pptx")
    assert r.rc == 0 and "warning: S1 notes #" in r.err, r


# --------------------------------------------------------------------------- 3 central-directory lie

def make_cd_lie(path, real_bytes, lie=4096):
    """Valid deck whose slide1.xml really inflates to real_bytes (spaces) while the local header and
    the central directory both claim `lie` bytes. Written in 1 MiB pieces (flat memory)."""
    base = build_basic_deck(Path(path).with_name("lie_base.pptx"), n=2)
    name = "ppt/slides/slide1.xml"
    with zipfile.ZipFile(base) as zin, zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for i in zin.infolist():
            data = zin.read(i.filename)
            if i.filename != name:
                z.writestr(i.filename, data)
                continue
            text = data.decode()
            k = text.index("<p:cSld")
            with z.open(name, "w") as w:
                w.write(text[:k].encode())
                left = real_bytes
                while left > 0:
                    n = min(left, MiB)
                    w.write(b" " * n)
                    left -= n
                w.write(text[k:].encode())
    buf = bytearray(Path(path).read_bytes())
    for sig, off, nlen_off, hdr in ((b"PK\x03\x04", 22, 26, 30), (b"PK\x01\x02", 24, 28, 46)):
        p = 0
        while (p := buf.find(sig, p)) >= 0:
            nlen = struct.unpack_from("<H", buf, p + nlen_off)[0]
            if bytes(buf[p + hdr:p + hdr + nlen]) == name.encode():
                struct.pack_into("<I", buf, p + off, lie)
            p += 4
    Path(path).write_bytes(bytes(buf))
    return Path(path)


def test_r1_3_cd_lie_huge_member_refused_cleanly_with_low_rss(tmp_path):
    """Header claims 4 KiB, the data inflates to 300 MiB: exit 2 with the zip-bomb message and a
    flat memory profile (before the fix: ~670 MB peak RSS and exit 1 'Bad CRC-32')."""
    pptx = make_cd_lie(tmp_path / "cdlie.pptx", 300 * MiB)
    assert pptx.stat().st_size < 2 * MiB
    for cmd in ("extract", "check"):
        r, rss = cli_proc(cmd, pptx, timeout=120)
        assert r.rc == 2, r
        assert "refusing" in r.err and "Traceback" not in r.err and "unexpected" not in r.err, r
        assert rss < 250 * MiB, f"{cmd}: peak RSS {rss // MiB} MiB"


def test_r1_3_cd_lie_small_mismatch_is_a_corrupt_zip(cli, tmp_path):
    pptx = make_cd_lie(tmp_path / "small.pptx", 8192)  # claims 4096, inflates to > 8192
    r = cli("extract", pptx)
    assert r.rc == 2 and "corrupt zip" in r.err, r


def test_r1_3_honest_deck_still_opens(cli, tmp_path):
    src = build_basic_deck(tmp_path / "ok.pptx", n=3)
    assert cli("extract", src).rc == 0
    assert cli("check", src).rc == 0


# --------------------------------------------------------------------------- 4 number-invalid

def test_r1_4_free_text_nan_and_infinity_do_not_fire(cli, tmp_path):
    src = build_basic_deck(tmp_path / "in.pptx", n=2)
    spec = write_spec(tmp_path / "s.yaml", [
        {"op": "rename", "slide": 2, "shape": "Body 2", "name": "NaN"},
        {"op": "alt_text", "slide": 2, "shape": "NaN", "text": "infinity"},
        {"op": "set_text", "slide": 1, "shape": "title", "text": "Inf -inf NaN"},
    ])
    out = tmp_path / "out.pptx"
    r = cli("apply", src, spec, "-o", out)
    assert r.rc == 0, r
    c = cli("check", out)
    assert c.rc == 0 and c.out.strip() == "ok", c


@pytest.mark.parametrize("attr,val", [("x", "NaN"), ("y", "-inf"), ("x", "Infinity")])
def test_r1_4_numeric_attribute_still_fires(cli, tmp_path, attr, val):
    src = build_basic_deck(tmp_path / "in.pptx", n=2)

    def fn(root):
        root.findall(".//p:sp", NS)[1].find(".//a:off", NS).set(attr, val)

    bad = rewrite_zip(src, tmp_path / "bad.pptx", edit={"ppt/slides/slide1.xml": xml_edit(fn)})
    r = cli("check", bad, "--json")
    assert r.rc == 1 and "number-invalid" in r.out, r


# --------------------------------------------------------------------------- 5 xsd override

def _bullet_deck(tmp_path, val):
    src = build_basic_deck(tmp_path / f"b{val}.pptx", n=2)

    def fn(root):
        p = root.find(".//a:p", NS)
        ppr = etree.SubElement(p, f"{{{A}}}pPr")
        p.insert(0, ppr)
        etree.SubElement(ppr, f"{{{A}}}buSzPct").set("val", val)

    return rewrite_zip(src, tmp_path / f"bu{val}.pptx", edit={"ppt/slides/slide1.xml": xml_edit(fn)})


@pytest.mark.parametrize("val", ["100000", "80000", "25000", "400000"])
def test_r1_5_powerpoint_bullet_size_passes_xsd(cli, tmp_path, val):
    r = cli("check", _bullet_deck(tmp_path, val), "--xsd")
    assert r.rc == 0, r


@pytest.mark.parametrize("val", ["10000", "500000", "abc"])
def test_r1_5_out_of_range_bullet_size_still_fails_xsd(cli, tmp_path, val):
    r = cli("check", _bullet_deck(tmp_path, val), "--xsd", "--json")
    assert r.rc == 1 and "buSzPct" in r.out, r


def test_r1_5_vendored_schemas_unedited(tmp_path):
    xsd = (Path(__file__).resolve().parents[1] / "deckkit" / "schemas" / "dml-main.xsd").read_text()
    assert '<xsd:pattern value="0*((2[5-9])|([3-9][0-9])|([1-3][0-9][0-9])|400)%"/>' in xsd


# --------------------------------------------------------------------------- 6 clear messages

def _clear(r):
    assert "unexpected" not in r.err and "DECKKIT_DEBUG" not in r.err and "Traceback" not in r.err, r


def test_r1_6_bad_yaml_spec_and_plan(tmp_path):
    src = build_basic_deck(tmp_path / "in.pptx", n=2)
    bad = tmp_path / "bad.yaml"
    bad.write_text("ops: [\n", encoding="utf-8")
    for cmd in ("apply", "animate"):
        out = tmp_path / f"{cmd}.pptx"
        r, _ = cli_proc(cmd, src, bad, "-o", out)
        assert r.rc == 1, r
        _clear(r)
        assert "invalid YAML" in r.err and "line" in r.err, r
        assert not out.exists()


def test_r1_6_animate_into_read_only_dir(tmp_path):
    if os.geteuid() == 0:
        pytest.skip("root ignores directory permissions")
    src = build_basic_deck(tmp_path / "in.pptx", n=2)
    plan = tmp_path / "plan.yaml"
    plan.write_text("slides:\n  1: {transition: fade}\n", encoding="utf-8")
    ro = tmp_path / "ro"
    ro.mkdir()
    ro.chmod(0o555)
    try:
        r, _ = cli_proc("animate", src, plan, "-o", ro / "o.pptx")
    finally:
        ro.chmod(0o755)
    assert r.rc == 1, r
    _clear(r)
    assert "cannot write" in r.err, r
    assert list(ro.iterdir()) == []


def _doctype_entity_deck(tmp_path):
    src = build_basic_deck(tmp_path / "in.pptx", n=2)

    def fn(d):
        head, body = d.split(b"?>", 1)
        return head + b'?><!DOCTYPE p:sld [<!ENTITY x "TEST_MOCK_ent">]>' + body.replace(
            b"title1word", b"title1word &x;", 1)

    return rewrite_zip(src, tmp_path / "ent.pptx", edit={"ppt/slides/slide1.xml": fn})


def test_r1_6_check_rejects_dtd_entity_like_apply(cli, tmp_path):
    """The deck parses, but python-pptx's save drops the DOCTYPE and leaves &x; undefined:
    check says xml-syntax, apply refuses with a clear message and writes nothing."""
    ent = _doctype_entity_deck(tmp_path)
    c = cli("check", ent, "--json")
    assert c.rc == 1 and "xml-syntax" in c.out and "DOCTYPE" in c.out, c
    spec = write_spec(tmp_path / "s.yaml", [{"op": "set_text", "slide": 2, "shape": "title", "text": "X"}])
    out = tmp_path / "out.pptx"
    r, _ = cli_proc("apply", ent, spec, "-o", out)
    assert r.rc == 1, r
    _clear(r)
    assert "cannot be reopened" in r.err, r
    assert not out.exists()
    assert [p.name for p in tmp_path.glob(".*tmp*")] == []


# --------------------------------------------------------------------------- 7 duplicate-name warning

def test_r1_7_animate_on_duplicate_member_deck_refuses_without_zipfile_warning(tmp_path):
    dup = duplicate_member_deck(tmp_path / "dup.pptx", tmp_path)
    plan = tmp_path / "plan.yaml"
    plan.write_text("slides:\n  2: {transition: fade}\n", encoding="utf-8")
    out = tmp_path / "out.pptx"
    r, _ = cli_proc("animate", dup, plan, "-o", out, env={"PYTHONWARNINGS": "default"})
    assert r.rc == 1, r
    assert "Duplicate name" not in r.err and "UserWarning" not in r.err, r.err
    assert "dup-member" in r.err
    assert not out.exists() and not Path(str(out) + ".tmp").exists()


def test_r1_7_apply_on_duplicate_member_deck_is_quiet(tmp_path):
    dup = duplicate_member_deck(tmp_path / "dup.pptx", tmp_path)
    spec = write_spec(tmp_path / "s.yaml", [{"op": "duplicate", "slide": 2}])
    r, _ = cli_proc("apply", dup, spec, "-o", tmp_path / "out.pptx", env={"PYTHONWARNINGS": "default"})
    assert "Duplicate name" not in r.err, r.err


# --------------------------------------------------------------------------- package data

def test_r1_pyproject_ships_schemas():
    tomllib = pytest.importorskip("tomllib")
    root = Path(__file__).resolve().parents[1]
    cfg = tomllib.loads((root / "pyproject.toml").read_text(encoding="utf-8"))
    assert "schemas/*" in cfg["tool"]["setuptools"]["package-data"]["deckkit"]
    assert list((root / "deckkit" / "schemas").glob("*.xsd"))


# --------------------------------------------------------------------------- r2 findings

@pytest.mark.parametrize("kind", ["undefined_entity", "doctype", "truncated"])
def test_r2_1_animate_on_hostile_slide_xml_fails_cleanly(tmp_path, kind):
    src = build_basic_deck(tmp_path / "in.pptx", n=2)
    with zipfile.ZipFile(src) as z:
        raw = z.read("ppt/slides/slide1.xml")
    if kind == "undefined_entity":
        bad = raw.replace(b"<p:cSld>", b"<p:cSld>&x;", 1)
    elif kind == "doctype":
        head, _, rest = raw.partition(b"?>")
        bad = head + b"?>\n<!DOCTYPE p:sld [<!ENTITY y \"z\">]>" + rest.replace(b"<p:cSld>", b"<p:cSld>&y;", 1)
    else:
        bad = raw[: len(raw) // 2]
    hostile = rewrite_zip(src, tmp_path / "bad.pptx", edit={"ppt/slides/slide1.xml": lambda _b: bad})
    plan = tmp_path / "plan.yaml"
    plan.write_text("slides:\n  1: {transition: fade}\n", encoding="utf-8")
    out = tmp_path / "out.pptx"
    r, _ = cli_proc("animate", hostile, plan, "-o", out)
    assert r.rc == 1, r
    assert "unexpected" not in r.err and "DECKKIT_DEBUG" not in r.err and "Traceback" not in r.err, r.err
    # python-pptx's loader already refuses undefined entities / truncation; DOCTYPEs reach animate
    assert ("slide 1" if kind == "doctype" else "cannot read as a pptx") in r.err, r.err
    assert not out.exists() and not Path(str(out) + ".tmp").exists()


@pytest.mark.parametrize("val", ["NaN", "inf", "-Infinity"])
def test_r2_2_p_tag_free_text_val_does_not_fire(cli, tmp_path, val):
    src = build_basic_deck(tmp_path / "in.pptx", n=2)
    prs = Presentation(str(src))
    tag = Part(PackURI("/ppt/tags/tag1.xml"), "application/vnd.openxmlformats-officedocument.presentationml.tags+xml",
               prs.part.package,
               ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                '<p:tagLst xmlns:p="%s"><p:tag name="SCORE" val="%s"/></p:tagLst>' % (NS["p"], val)).encode())
    prs.part.relate_to(tag, RT.TAGS)
    tagged = tmp_path / "tagged.pptx"
    prs.save(str(tagged))
    c = cli("check", tagged)
    assert c.rc == 0 and c.out.strip() == "ok", c


def test_r2_2_strval_free_text_val_does_not_fire_but_fltval_does(cli, tmp_path):
    src = build_basic_deck(tmp_path / "in.pptx", n=2)

    def add(tagname):
        def fn(root):
            el = etree.SubElement(root.find(".//p:cSld", NS), f"{{{NS['p']}}}{tagname}")
            el.set("val", "NaN")
        return xml_edit(fn)

    ok = rewrite_zip(src, tmp_path / "ok.pptx", edit={"ppt/slides/slide1.xml": add("strVal")})
    bad = rewrite_zip(src, tmp_path / "bad.pptx", edit={"ppt/slides/slide1.xml": add("fltVal")})
    # the element placement is not schema-valid; only the number-invalid rule is under test
    assert "number-invalid" not in cli("check", ok, "--json").out
    assert "number-invalid" in cli("check", bad, "--json").out
