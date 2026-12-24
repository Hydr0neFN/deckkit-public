"""Hardening H2: delete/order of a slide that another slide links to (hlinksldjump, custom show).

Decided behaviour (user, 2026-10-21): remove the link, keep the shape, warn `S<n> #<id>` on stderr.
"""
import re

import pytest
from lxml import etree
from pptx import Presentation
from pptx.util import Inches

from conftest import NS, add_textbox, check_package, members, new_prs, snapshot, write_spec
from test_harden2_common import RT_SLIDE, cli, extract_md, extract_titles  # noqa: F401

JUMP = "ppaction://hlinksldjump"
TITLE = "TEST_MOCK slide {}"


def _hlink(rid):
    return etree.fromstring(
        f'<a:hlinkClick xmlns:a="{NS["a"]}" xmlns:r="{NS["r"]}" r:id="{rid}" action="{JUMP}"/>')


def build_link_deck(path, kind="shape", src=3, dst=2, keep_link_to=1, custshow=None):
    """3 slides titled TEST_MOCK slide k. Slide `src` holds textbox "Link box" whose click
    (kind="shape": p:cNvPr/a:hlinkClick; kind="run": a:rPr/a:hlinkClick) jumps to slide `dst`,
    and textbox "Keep link" whose run jumps to slide `keep_link_to` (None = no such box).
    custshow: list of slide numbers for a custom show "TEST_MOCK show" in presentation.xml.
    Returns {"path", "link_id", "keep_id"}."""
    prs = new_prs(wide=True)
    for k in range(1, 4):
        s = prs.slides.add_slide(prs.slide_layouts[5])
        s.shapes.title.text = TITLE.format(k)
    s_src, s_dst = prs.slides[src - 1], prs.slides[dst - 1]
    box = add_textbox(s_src, 1, 3, 4, 1, ["go to slide 2"], name="Link box")
    rid = s_src.part.relate_to(s_dst.part, RT_SLIDE)
    if kind == "shape":
        box._element.nvSpPr.cNvPr.append(_hlink(rid))
    else:
        box.text_frame.paragraphs[0].runs[0]._r.get_or_add_rPr().append(_hlink(rid))
    keep_id = None
    if keep_link_to:
        keep = add_textbox(s_src, 1, 4.5, 4, 1, ["back to start"], name="Keep link")
        krid = s_src.part.relate_to(prs.slides[keep_link_to - 1].part, RT_SLIDE)
        keep.text_frame.paragraphs[0].runs[0]._r.get_or_add_rPr().append(_hlink(krid))
        keep_id = keep.shape_id
    if custshow:
        pres = prs.part._element
        ids = [sid.get(f"{{{NS['r']}}}id") for sid in pres.sldIdLst]
        sld = "".join(f'<p:sld r:id="{ids[n - 1]}"/>' for n in custshow)
        lst = etree.fromstring(
            f'<p:custShowLst xmlns:p="{NS["p"]}" xmlns:r="{NS["r"]}"><p:custShow '
            f'name="TEST_MOCK show" id="0"><p:sldLst>{sld}</p:sldLst></p:custShow></p:custShowLst>')
        pres.find("p:notesSz", NS).addnext(lst)
    prs.save(str(path))
    return {"path": path, "link_id": box.shape_id, "keep_id": keep_id}


def _apply(cli, tmp_path, src, ops, *extra, name="out.pptx"):
    out = tmp_path / name
    r = cli("apply", src, write_spec(tmp_path / f"{name}.yaml", ops), "-o", out, *extra)
    return r, out


def _slide_by_title(prs, title):
    found = [s for s in prs.slides if s.shapes.title is not None and s.shapes.title.text == title]
    assert len(found) == 1, f"{title!r} appears on {len(found)} slides"
    return found[0]


def _shape(slide, name):
    found = [sh for sh in slide.shapes if sh.name == name]
    assert len(found) == 1, f"shape {name!r}: {len(found)} found"
    return found[0]


def assert_link_removed(cli, tmp_path, out, kept, src_title=TITLE.format(3), keep_to=1):
    """kept: old slide numbers in output order. Checks G4, extract, link removal, shape kept."""
    check_package(out)
    md = extract_md(cli, out, tmp_path, name=f"{out.stem}.md")
    assert extract_titles(md) == [(i + 1, TITLE.format(k)) for i, k in enumerate(kept)], md
    prs = Presentation(str(out))
    assert [s.shapes.title.text for s in prs.slides] == [TITLE.format(k) for k in kept]
    dropped = [TITLE.format(k) for k in (1, 2, 3) if k not in kept]
    for name, data in members(out).items():
        if name.startswith("ppt/slides/") and name.endswith(".xml"):
            for t in dropped:
                assert t.encode() not in data, f"deleted slide {t!r} still in {name}"
    slide = _slide_by_title(prs, src_title)
    box = _shape(slide, "Link box")
    assert box.text_frame.text == "go to slide 2"
    assert list(box._element.iter(f"{{{NS['a']}}}hlinkClick")) == [], "link to dropped slide kept"
    slide_rels = {rid: rel for rid, rel in slide.part.rels.items() if rel.reltype == RT_SLIDE}
    if keep_to is None:
        assert slide_rels == {}, "slide-jump rel to the dropped slide left behind"
        return
    keep = _shape(slide, "Keep link")
    links = list(keep._element.iter(f"{{{NS['a']}}}hlinkClick"))
    assert len(links) == 1, "link to a kept slide must stay"
    rid = links[0].get(f"{{{NS['r']}}}id")
    assert links[0].get("action") == JUMP
    assert rid in slide_rels
    target = slide_rels[rid].target_part
    assert target is _slide_by_title(prs, TITLE.format(keep_to)).part
    assert len(slide_rels) == 1, f"stale slide rels left: {sorted(slide_rels)}"


def _warns(err, slides, shape_id):
    """stderr names the link source as S<n> #<id> (n: either numbering, see handoff)."""
    pat = r"\bS(%s) #%d\b" % ("|".join(str(n) for n in slides), shape_id)
    return re.search(pat, err) is not None


# --------------------------------------------------------------------------- delete

@pytest.mark.parametrize("kind", ["shape", "run"])
def test_H2_delete_linked_slide(cli, tmp_path, kind):
    """H2: delete slide 2 that slide 3 jumps to: G4 (no dup members), extract = slides 1,3 with
    their own titles, link + rel removed, shape kept, stderr warns S<n> #<id>."""
    fx = build_link_deck(tmp_path / "in.pptx", kind=kind)
    r, out = _apply(cli, tmp_path, fx["path"], [{"op": "delete", "slides": [2]}])
    assert r.rc == 0, r
    assert_link_removed(cli, tmp_path, out, kept=[1, 3])
    assert _warns(r.err, (3, 2), fx["link_id"]), r.err


def test_H2_delete_warning_names_source_slide(cli, tmp_path):
    """H2: source on slide 1 (same number before and after the delete): stderr has `S1 #<id>`
    and does not name the kept link."""
    fx = build_link_deck(tmp_path / "in.pptx", src=1, dst=2, keep_link_to=3)
    r, out = _apply(cli, tmp_path, fx["path"], [{"op": "delete", "slides": [2]}])
    assert r.rc == 0, r
    assert_link_removed(cli, tmp_path, out, kept=[1, 3], src_title=TITLE.format(1), keep_to=3)
    assert _warns(r.err, (1,), fx["link_id"]), r.err
    assert not re.search(r"#%d\b" % fx["keep_id"], r.err), r.err


def test_H2_delete_without_other_links(cli, tmp_path):
    """H2: the only slide-jump rel of the source goes away with the link."""
    fx = build_link_deck(tmp_path / "in.pptx", keep_link_to=None)
    r, out = _apply(cli, tmp_path, fx["path"], [{"op": "delete", "slides": [2]}])
    assert r.rc == 0, r
    assert_link_removed(cli, tmp_path, out, kept=[1, 3], keep_to=None)


def test_H2_delete_dry_run_warns_and_writes_nothing(cli, tmp_path):
    """H2: --dry-run prints the same S<n> #<id> warning and writes nothing."""
    fx = build_link_deck(tmp_path / "in.pptx")
    spec = write_spec(tmp_path / "spec.yaml", [{"op": "delete", "slides": [2]}])
    before = snapshot(tmp_path)
    r = cli("apply", fx["path"], spec, "-o", tmp_path / "out.pptx", "--dry-run")
    assert r.rc == 0, r
    assert snapshot(tmp_path) == before
    assert _warns(r.err, (3, 2), fx["link_id"]), r.err


def test_H2_duplicate_then_delete_cleans_both_sources(cli, tmp_path):
    """H2: two slides linking to the dropped slide (original + duplicate) are both cleaned."""
    fx = build_link_deck(tmp_path / "in.pptx", keep_link_to=None)
    r, out = _apply(cli, tmp_path, fx["path"], [{"op": "duplicate", "slide": 3},
                                                {"op": "delete", "slides": [2]}])
    assert r.rc == 0, r
    check_package(out)
    prs = Presentation(str(out))
    assert [s.shapes.title.text for s in prs.slides] == [TITLE.format(k) for k in (1, 3, 3)]
    for slide in list(prs.slides)[1:]:
        box = _shape(slide, "Link box")
        assert box.text_frame.text == "go to slide 2"
        assert list(box._element.iter(f"{{{NS['a']}}}hlinkClick")) == []
        assert [rel for rel in slide.part.rels.values() if rel.reltype == RT_SLIDE] == []
    assert len(re.findall(r"\bS\d+ #%d\b" % fx["link_id"], r.err)) >= 2, r.err


# --------------------------------------------------------------------------- order

@pytest.mark.parametrize("kind", ["shape", "run"])
def test_H2_order_drops_linked_slide(cli, tmp_path, kind):
    """H2: order keep [3, 1] drops slide 2: G4, extract = old 3, old 1 in that order, link
    removed, shape kept, warning."""
    fx = build_link_deck(tmp_path / "in.pptx", kind=kind)
    r, out = _apply(cli, tmp_path, fx["path"], [{"op": "order", "keep": [3, 1]}])
    assert r.rc == 0, r
    assert_link_removed(cli, tmp_path, out, kept=[3, 1])
    assert _warns(r.err, (3, 1), fx["link_id"]), r.err


def test_H2_order_dry_run_warns_and_writes_nothing(cli, tmp_path):
    """H2: order --dry-run warns about the link that would be removed, writes nothing."""
    fx = build_link_deck(tmp_path / "in.pptx")
    spec = write_spec(tmp_path / "spec.yaml", [{"op": "order", "keep": [3, 1]}])
    before = snapshot(tmp_path)
    r = cli("apply", fx["path"], spec, "-o", tmp_path / "out.pptx", "--dry-run")
    assert r.rc == 0, r
    assert snapshot(tmp_path) == before
    assert _warns(r.err, (3, 1), fx["link_id"]), r.err


def test_H2_order_keeping_all_slides_keeps_links(cli, tmp_path):
    """H2 (boundary): reorder without dropping: the jump still targets slide 'TEST_MOCK slide 2'."""
    fx = build_link_deck(tmp_path / "in.pptx", keep_link_to=None)
    r, out = _apply(cli, tmp_path, fx["path"], [{"op": "order", "keep": [3, 2, 1]}])
    assert r.rc == 0, r
    check_package(out)
    prs = Presentation(str(out))
    slide = _slide_by_title(prs, TITLE.format(3))
    links = list(_shape(slide, "Link box")._element.iter(f"{{{NS['a']}}}hlinkClick"))
    assert len(links) == 1
    rel = slide.part.rels[links[0].get(f"{{{NS['r']}}}id")]
    assert rel.target_part is _slide_by_title(prs, TITLE.format(2)).part
    assert not re.search(r"\bS\d+ #%d\b" % fx["link_id"], r.err), r.err


# --------------------------------------------------------------------------- custom show

def _custshow_targets(out):
    """Titles of the slides listed by every custom show (r:id resolved via presentation rels)."""
    prs = Presentation(str(out))
    pres = prs.part._element
    rels = prs.part.rels
    shows = {}
    for show in pres.iter(f"{{{NS['p']}}}custShow"):
        titles = []
        for sld in show.iter(f"{{{NS['p']}}}sld"):
            rid = sld.get(f"{{{NS['r']}}}id")
            assert rid in rels, f"custom show r:id {rid} has no presentation rel"
            part = rels[rid].target_part
            match = [s for s in prs.slides if s.part is part]
            assert match, f"custom show {rid} points at a slide not in sldIdLst"
            titles.append(match[0].shapes.title.text)
        shows[show.get("name")] = titles
    return shows


@pytest.mark.parametrize("op", [{"op": "delete", "slides": [2]}, {"op": "order", "keep": [3, 1]}],
                         ids=["delete", "order"])
def test_H2_custom_show_ref_dropped(cli, tmp_path, op):
    """H2: a custShowLst listing slides 1 and 2: after dropping slide 2 the package is valid (G4),
    extract shows only kept slides, and the show lists only slide 1 (no dangling r:id)."""
    fx = build_link_deck(tmp_path / "in.pptx", keep_link_to=None, custshow=[1, 2])
    r, out = _apply(cli, tmp_path, fx["path"], [op])
    assert r.rc == 0, r
    kept = [1, 3] if op["op"] == "delete" else [3, 1]
    assert_link_removed(cli, tmp_path, out, kept=kept, keep_to=None)
    assert _custshow_targets(out) == {"TEST_MOCK show": [TITLE.format(1)]}


def test_H2_custom_show_only_ref_without_hyperlink(cli, tmp_path):
    """H2: custom-show ref alone (no hyperlink on the deck) is also cleaned on delete."""
    prs = new_prs(wide=True)
    for k in range(1, 4):
        prs.slides.add_slide(prs.slide_layouts[5]).shapes.title.text = TITLE.format(k)
    pres = prs.part._element
    ids = [sid.get(f"{{{NS['r']}}}id") for sid in pres.sldIdLst]
    pres.find("p:notesSz", NS).addnext(etree.fromstring(
        f'<p:custShowLst xmlns:p="{NS["p"]}" xmlns:r="{NS["r"]}"><p:custShow name="TEST_MOCK show"'
        f' id="0"><p:sldLst><p:sld r:id="{ids[1]}"/><p:sld r:id="{ids[2]}"/></p:sldLst>'
        f'</p:custShow></p:custShowLst>'))
    src = tmp_path / "in.pptx"
    prs.save(str(src))
    r, out = _apply(cli, tmp_path, src, [{"op": "delete", "slides": [2]}])
    assert r.rc == 0, r
    check_package(out)
    md = extract_md(cli, out, tmp_path)
    assert extract_titles(md) == [(1, TITLE.format(1)), (2, TITLE.format(3))], md
    assert _custshow_targets(out) == {"TEST_MOCK show": [TITLE.format(3)]}
