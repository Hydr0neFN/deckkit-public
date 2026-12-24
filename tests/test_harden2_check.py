"""Hardening H17: `deck check <pptx> [--json]` and the pre-save check in apply/animate/import.

Each check fires on a fixture built to violate only it (a clean python-pptx deck rewritten with
zipfile + lxml); the clean deck exits 0 with no findings.
"""
import copy

import pytest
from lxml import etree
from pptx.util import Inches

from conftest import (NS, CategoryChartData, XL_CHART_TYPE, add_basic_slide, build_basic_deck,
                      make_png, md5_file, new_prs, write_spec, write_yaml)
from test_harden2_common import (NS_CT, NS_P14, RT_IMAGE, RT_LAYOUT, check_findings, cli,  # noqa: F401
                                 dumps, q, read_member, rels_name, rewrite_zip, xml_edit)

S1, S2, S3 = "ppt/slides/slide1.xml", "ppt/slides/slide2.xml", "ppt/slides/slide3.xml"
PRES = "ppt/presentation.xml"
CT = "[Content_Types].xml"
NS_PR = "http://schemas.openxmlformats.org/package/2006/relationships"
SLIDE1_TOKENS = ("slide1.xml", "S1")


def build_clean(path, png):
    """3 slides (title, body, notes); S1 + chart, S2 + picture, S3 + table + external link."""
    prs = new_prs(wide=True)
    for k in range(1, 4):
        add_basic_slide(prs, k)
    cd = CategoryChartData()
    cd.categories = ["a", "b"]
    cd.add_series("s", (1, 2))
    prs.slides[0].shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(7), Inches(2),
                                   Inches(4), Inches(3), cd).name = "Chart"
    prs.slides[1].shapes.add_picture(str(png), Inches(7), Inches(1.8), width=Inches(2)).name = "Pic"
    tbl = prs.slides[2].shapes.add_table(2, 2, Inches(7), Inches(2), Inches(3), Inches(1))
    tbl.name = "Tbl"
    tbl.table.cell(0, 0).text = "cell"
    run = prs.slides[2].shapes[1].text_frame.paragraphs[0].runs[0]
    run.hyperlink.address = "https://example.com/TEST_MOCK"
    prs.save(str(path))
    return path


@pytest.fixture
def clean(tmp_path):
    return build_clean(tmp_path / "clean.pptx", make_png(tmp_path / "img.png", 400, 300))


# --------------------------------------------------------------------------- corruptions
# each: fn(clean_path) -> kwargs for rewrite_zip; tokens: one of them must appear in the report

def _add_rel(rid, rtype, target):
    def fn(root):
        etree.SubElement(root, f"{{{NS_PR}}}Relationship", Id=rid, Type=rtype, Target=target)
    return xml_edit(fn)


def _rel_of_type(root, rtype):
    return [r for r in root if r.get("Type") == rtype]


def c_dup_member(src):
    return {"add": [(S2, read_member(src, S1))]}


def c_missing_rel_target(src):
    return {"edit": {rels_name(S1): _add_rel("rId900", RT_IMAGE, "../media/TEST_MOCK_missing.png")}}


def c_content_type_missing(src):
    def fn(root):
        for d in root.findall(f"{{{NS_CT}}}Default"):
            if d.get("Extension") == "png":
                root.remove(d)
    return {"edit": {CT: xml_edit(fn)}}


def c_override_missing_part(src):
    def fn(root):
        etree.SubElement(root, f"{{{NS_CT}}}Override", PartName="/ppt/slides/TEST_MOCK_gone.xml",
                         ContentType="application/vnd.openxmlformats-officedocument."
                                     "presentationml.slide+xml")
    return {"edit": {CT: xml_edit(fn)}}


def c_dup_rid(src):
    def fn(root):
        layout = _rel_of_type(root, RT_LAYOUT)[0]
        notes = [r for r in root if r.get("Type").endswith("/notesSlide")][0]
        notes.set("Id", layout.get("Id"))
    return {"edit": {rels_name(S2): xml_edit(fn)}}


def c_dangling_embed(src):
    def fn(root):
        root.find(".//a:blip", NS).set(q("r", "embed"), "rId999")
    return {"edit": {S2: xml_edit(fn)}}


def c_dangling_rid(src):
    def fn(root):
        chart = root.find(".//{http://schemas.openxmlformats.org/drawingml/2006/chart}chart")
        chart.set(q("r", "id"), "rId998")
    return {"edit": {S1: xml_edit(fn)}}


def c_dup_shape_id(src):
    def fn(root):
        ids = root.findall(".//p:cNvPr", NS)
        ids[2].set("id", ids[1].get("id"))  # body textbox gets the title's id
    return {"edit": {S1: xml_edit(fn)}}


def c_dup_sldid(src):
    def fn(root):
        sids = root.find("p:sldIdLst", NS)
        sids[2].set("id", sids[1].get("id"))
    return {"edit": {PRES: xml_edit(fn)}}


def c_dup_sldmasterid(src):
    def fn(root):
        lst = root.find("p:sldMasterIdLst", NS)
        lst.append(copy.deepcopy(lst[0]))
    return {"edit": {PRES: xml_edit(fn)}}


def c_sldid_below_256(src):
    def fn(root):
        root.find("p:sldIdLst", NS)[0].set("id", "255")
    return {"edit": {PRES: xml_edit(fn)}}


def c_notes_backref(src):
    def fn(root):
        [r for r in root if r.get("Type").endswith("/slide")][0].set("Target", "../slides/slide2.xml")
    return {"edit": {rels_name("ppt/notesSlides/notesSlide1.xml"): xml_edit(fn)}}


def c_section_missing_id(src):
    def fn(root):
        ext_lst = etree.SubElement(root, q("p", "extLst"))
        ext = etree.SubElement(ext_lst, q("p", "ext"), uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}")
        sec_lst = etree.SubElement(ext, f"{{{NS_P14}}}sectionLst", nsmap={"p14": NS_P14})
        sec = etree.SubElement(sec_lst, f"{{{NS_P14}}}section", name="TEST_MOCK section",
                               id="{11111111-2222-3333-4444-555555555555}")
        ids = etree.SubElement(sec, f"{{{NS_P14}}}sldIdLst")
        for sid in [s.get("id") for s in root.find("p:sldIdLst", NS)] + ["9999"]:
            etree.SubElement(ids, f"{{{NS_P14}}}sldId", id=sid)
    return {"edit": {PRES: xml_edit(fn)}}


def c_empty_txbody(src):
    def fn(root):
        body = root.findall(".//p:sp", NS)[1].find("p:txBody", NS)
        for child in list(body):
            body.remove(child)
    return {"edit": {S1: xml_edit(fn)}}


def c_colour(val):
    def corrupt(src):
        def fn(root):
            rpr = root.findall(".//p:sp", NS)[1].find(".//a:rPr", NS)
            fill = etree.SubElement(rpr, q("a", "solidFill"))
            etree.SubElement(fill, q("a", "srgbClr"), val=val)
        return {"edit": {S1: xml_edit(fn)}}
    return corrupt


def c_number(val):
    def corrupt(src):
        def fn(root):
            root.findall(".//p:sp", NS)[1].find(".//a:off", NS).set("x", val)
        return {"edit": {S1: xml_edit(fn)}}
    return corrupt


def c_two_table_styles(src):
    def fn(root):
        tblpr = root.find(".//a:tblPr", NS)
        sid = etree.SubElement(tblpr, q("a", "tableStyleId"))
        sid.text = "{073A0DAA-6AF3-43AB-8588-CEC1D06C72B9}"
        assert len(tblpr.findall("a:tableStyleId", NS)) == 2, "fixture: expected one style id"
    return {"edit": {S3: xml_edit(fn)}}


def c_no_layout_rel(src):
    def fn(root):
        for r in _rel_of_type(root, RT_LAYOUT):
            root.remove(r)
    return {"edit": {rels_name(S1): xml_edit(fn)}}


def c_two_layout_rels(src):
    return {"edit": {rels_name(S1): _add_rel("rId901", RT_LAYOUT, "../slideLayouts/slideLayout2.xml")}}


def c_bad_prst(src):
    def fn(root):
        root.find(".//a:prstGeom", NS).set("prst", "TEST_MOCK_shape")
    return {"edit": {S1: xml_edit(fn)}}


CASES = [
    ("dup_member", c_dup_member, ("slide2.xml",)),
    ("missing_rel_target", c_missing_rel_target, ("TEST_MOCK_missing.png",)),
    ("content_type_missing", c_content_type_missing, ("image1.png", "png")),
    ("override_missing_part", c_override_missing_part, ("TEST_MOCK_gone.xml",)),
    ("dup_rid", c_dup_rid, ("rId1",)),
    ("dangling_r_embed", c_dangling_embed, ("rId999",)),
    ("dangling_r_id", c_dangling_rid, ("rId998",)),
    ("dup_shape_id", c_dup_shape_id, SLIDE1_TOKENS),
    ("dup_sldId", c_dup_sldid, ("257",)),
    ("dup_sldMasterId", c_dup_sldmasterid, ("2147483648",)),
    ("sldId_below_256", c_sldid_below_256, ("255",)),
    ("notes_backref", c_notes_backref, ("notesSlide1",)),
    ("section_missing_sldId", c_section_missing_id, ("9999",)),
    ("empty_txBody", c_empty_txbody, SLIDE1_TOKENS),
    ("colour_3_digits", c_colour("FFF"), ("FFF",)),
    ("colour_not_hex", c_colour("GG0000"), ("GG0000",)),
    ("number_nan", c_number("NaN"), ("NaN",)),
    ("number_inf", c_number("INF"), ("INF",)),
    ("number_neg_inf", c_number("-inf"), ("-inf",)),
    ("two_tableStyleId", c_two_table_styles, ("slide3.xml", "S3")),
    ("no_layout_rel", c_no_layout_rel, SLIDE1_TOKENS),
    ("two_layout_rels", c_two_layout_rels, SLIDE1_TOKENS),
    ("bad_prstGeom", c_bad_prst, ("TEST_MOCK_shape",)),
]


def _corrupt(clean, tmp_path, name, fn):
    return rewrite_zip(clean, tmp_path / f"bad_{name}.pptx", **fn(clean))


# --------------------------------------------------------------------------- deck check

def test_H17_clean_deck_exit_0(cli, clean):
    """H17: clean deck (chart, picture, table, notes, external link) -> exit 0, no findings."""
    before = md5_file(clean)
    r, findings = check_findings(cli, clean)
    assert r.rc == 0, r
    assert findings == [], findings
    r = cli("check", clean)
    assert r.rc == 0, r
    assert md5_file(clean) == before


def test_H17_minimal_default_deck_clean(cli, tmp_path):
    """H17: a plain python-pptx deck (basic slides, no notes) -> exit 0."""
    src = build_basic_deck(tmp_path / "basic.pptx", n=2, notes=False)
    r, findings = check_findings(cli, src)
    assert r.rc == 0 and findings == [], r


@pytest.mark.parametrize("name,fn,tokens", CASES, ids=[c[0] for c in CASES])
def test_H17_check_fires(cli, clean, tmp_path, name, fn, tokens):
    """H17: each check fires on a deck that violates only it: exit 1, non-empty JSON findings,
    the report names the offending member/id; input unchanged."""
    bad = _corrupt(clean, tmp_path, name, fn)
    before = md5_file(bad)
    r, findings = check_findings(cli, bad)
    assert r.rc == 1, r
    assert isinstance(findings, list) and findings, r
    assert "Traceback (most recent call last)" not in r.err
    report = dumps(findings)
    assert any(t in report for t in tokens), f"none of {tokens} in {report[:600]}"
    plain = cli("check", bad)
    assert plain.rc == 1, plain
    assert any(t in plain.out + plain.err for t in tokens), plain
    assert md5_file(bad) == before


def test_H17_help_and_bad_input(cli, tmp_path):
    """H17 (misuse): --help exits 0; missing file / non-zip input -> nonzero, no traceback."""
    assert cli("check", "--help").rc == 0
    junk = tmp_path / "junk.pptx"
    junk.write_bytes(b"TEST_MOCK not a zip" * 50)
    for target in (tmp_path / "TEST_MOCK_missing.pptx", junk):
        r = cli("check", target)
        assert r.rc in (1, 2), r
        assert "Traceback (most recent call last)" not in r.err, r.err


# --------------------------------------------------------------------------- pre-save check

def _assert_not_saved(r, outdir, out):
    assert r.rc not in (0, None), r
    assert "Traceback (most recent call last)" not in r.err, r.err
    assert not out.exists(), "output saved although it fails check"
    assert list(outdir.iterdir()) == [], f"left behind: {list(outdir.iterdir())}"


def _outdir(tmp_path):
    d = tmp_path / "outdir"
    d.mkdir()
    return d, d / "out.pptx"


@pytest.mark.parametrize("name,fn", [("empty_txBody", c_empty_txbody),
                                     ("colour_3_digits", c_colour("FFF")),
                                     ("bad_prstGeom", c_bad_prst)])
def test_H17_import_of_bad_slide_not_saved(cli, clean, tmp_path, name, fn):
    """H17: import copying a slide that fails check into a clean deck -> nonzero, no -o file."""
    dirty = _corrupt(clean, tmp_path, name, fn)
    dst = build_basic_deck(tmp_path / "dst.pptx", n=2, wide=True)
    outdir, out = _outdir(tmp_path)
    spec = write_spec(tmp_path / "spec.yaml",
                      [{"op": "import", "from": str(dirty), "slides": "1", "at": 2}])
    r = cli("apply", dst, spec, "-o", out)
    _assert_not_saved(r, outdir, out)


@pytest.mark.parametrize("op", [
    {"op": "font", "slide": 1, "shape": "title", "color": "12345"},
    {"op": "move", "slide": 1, "shape": "title", "x": float("nan")},
    {"op": "move", "slide": 1, "shape": "title", "w": float("inf")},
], ids=["colour_5_digits", "move_nan", "move_inf"])
def test_H17_apply_producing_violation_not_saved(cli, tmp_path, op):
    """H17: an apply op whose result would fail check (bad colour, NaN/inf geometry) -> nonzero,
    no -o file, no temp file."""
    src = build_basic_deck(tmp_path / "in.pptx", n=2)
    outdir, out = _outdir(tmp_path)
    r = cli("apply", src, write_spec(tmp_path / "spec.yaml", [op]), "-o", out)
    _assert_not_saved(r, outdir, out)


def test_H17_animate_producing_violation_not_saved(cli, tmp_path):
    """H17: `deck animate` with a NaN duration -> nonzero, no -o file."""
    src = build_basic_deck(tmp_path / "in.pptx", n=2)
    plan = write_yaml(tmp_path / "plan.yaml",
                      {"slides": {1: {"transition": "fade", "dur": float("nan")}}})
    outdir, out = _outdir(tmp_path)
    r = cli("animate", src, plan, "-o", out)
    _assert_not_saved(r, outdir, out)


def test_H17_apply_clean_result_still_saved(cli, clean, tmp_path):
    """H17 (boundary): the pre-save check does not block a normal edit of a clean deck."""
    out = tmp_path / "ok.pptx"
    spec = write_spec(tmp_path / "ok.yaml",
                      [{"op": "set_text", "slide": 1, "shape": "title", "text": "TEST_MOCK ok"}])
    r = cli("apply", clean, spec, "-o", out)
    assert r.rc == 0 and out.exists(), r
    r, findings = check_findings(cli, out)
    assert r.rc == 0 and findings == [], r
