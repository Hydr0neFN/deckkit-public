"""Prototype additions: remove_shape op, extract anim summary."""
from pptx import Presentation

from conftest import (build_picture_deck, check_package, inject_xml, make_png, members,
                      shape_by_name, write_spec)

TIMING = """<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" nodeType="tmRoot"><p:childTnLst>
<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>
<p:par><p:cTn id="3" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst>
<p:par><p:cTn id="4" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>
<p:par><p:cTn id="5" presetID="1" presetClass="entr" presetSubtype="0" fill="hold" nodeType="clickEffect">
<p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:set><p:cBhvr><p:cTn id="6" dur="1" fill="hold"/>
<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>
</p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set></p:childTnLst></p:cTn></p:par>
</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>
</p:childTnLst></p:cTn></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>"""


def _pic_deck(tmp_path, animate=False):
    src = tmp_path / "pic.pptx"
    build_picture_deck(src, make_png(tmp_path / "a.png", 40, 30))
    if animate:
        prs = Presentation(str(src))
        s = prs.slides[1]
        inject_xml(s, TIMING.replace("{spid}", str(shape_by_name(s, "Pic").shape_id)))
        prs.save(str(src))
    return src


def test_remove_shape_drops_picture_and_media(deck, tmp_path):
    src = _pic_deck(tmp_path)
    before = [m for m in members(src) if m.startswith("ppt/media/")]
    out = tmp_path / "out.pptx"
    r = deck("apply", src, write_spec(tmp_path / "s.yaml",
             [{"op": "remove_shape", "slide": 2, "shape": "Pic"}]), "-o", out)
    assert r.rc == 0, r
    check_package(out)
    names = [sh.name for sh in Presentation(str(out)).slides[1].shapes]
    assert "Pic" not in names
    assert before and not [m for m in members(out) if m.startswith("ppt/media/")]


def test_remove_shape_refuses_animated(deck, tmp_path):
    src = _pic_deck(tmp_path, animate=True)
    out = tmp_path / "out.pptx"
    r = deck("apply", src, write_spec(tmp_path / "s.yaml",
             [{"op": "remove_shape", "slide": 2, "shape": "Pic"}]), "-o", out)
    assert r.rc != 0 and "animated" in (r.err + r.out)
    assert not out.exists()


def test_extract_lists_anim_steps(deck, tmp_path):
    src = _pic_deck(tmp_path, animate=True)
    md = tmp_path / "d.md"
    assert deck("extract", src, "-o", md).rc == 0
    line = [ln for ln in md.read_text().splitlines() if ln.startswith("anim:")]
    assert len(line) == 1 and "[click 1] in #" in line[0]
