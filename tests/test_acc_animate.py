"""Acceptance: animate (N1-N4)."""
import importlib
import zipfile

import pytest
from lxml import etree
from pptx import Presentation

from conftest import (NS, add_textbox, build_basic_deck, check_package, cnvpr_ids, ctn_ids,
                      inject_xml, md5_file, shape_by_name, slide_partname, snapshot, timing_spids,
                      write_yaml)

OLD_TIMING = ('<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" '
              'nodeType="tmRoot"/></p:par></p:tnLst></p:timing>')
OLD_TRANSITION = '<p:transition spd="slow"><p:push dir="u"/></p:transition>'


def anim_deck(path):
    """4 slides; slide 2 gets two extra boxes; slide 2 has a push transition; slide 3 has an
    existing (unplanned) p:timing."""
    build_basic_deck(path, n=4)
    prs = Presentation(str(path))
    s2 = prs.slides[1]
    add_textbox(s2, 7.0, 1.8, 2.5, 1.0, ["extra A"], name="ExtraA")
    add_textbox(s2, 7.0, 3.2, 2.5, 1.0, ["extra B"], name="ExtraB")
    inject_xml(s2, OLD_TRANSITION)
    inject_xml(prs.slides[2], OLD_TIMING)
    prs.save(str(path))
    return path


def ids(path, n, *names):
    s = Presentation(str(path)).slides[n - 1]
    return [shape_by_name(s, nm).shape_id for nm in names]


def plan_for(path, with_transition=True):
    a, b, body2 = ids(path, 2, "ExtraA", "ExtraB", "Body 2")
    (body4,) = ids(path, 4, "Body 4")
    s2 = {"builds": [{"shapes": [body2, a], "effect": "wipe", "dir": "left"}, {"shapes": [b]}]}
    if with_transition:
        s2 = dict({"transition": "fade", "dur": 0.8}, **s2)
    return {"defaults": {"dur": 0.7, "build": "fade", "gap_ms": 100},
            "slides": {2: s2, 4: {"transition": "push", "builds": [{"shapes": [body4]}]}}}


def zip_infos(path):
    with zipfile.ZipFile(path) as z:
        return [(i.filename, i.compress_type) for i in z.infolist()], \
            {n: z.read(n) for n in z.namelist()}


def run_animate(deck, tmp_path, src, plan, name="out.pptx"):
    out = tmp_path / name
    r = deck("animate", src, write_yaml(tmp_path / f"{name}.plan.yaml", plan), "-o", out)
    assert r.rc == 0, r
    check_package(out)
    return out


def assert_only_planned_changed(src, out, planned):
    (si, sb), (oi, ob) = zip_infos(src), zip_infos(out)
    assert oi == si, "member order or compress_type changed"
    changed = {n for n in sb if sb[n] != ob[n]}
    expected = {slide_partname(src, k) for k in planned}
    assert changed == expected, f"changed {sorted(changed)} expected {sorted(expected)}"


def test_N1_only_planned_slides_change(deck, tmp_path):
    src = anim_deck(tmp_path / "in.pptx")
    out = run_animate(deck, tmp_path, src, plan_for(src))
    assert_only_planned_changed(src, out, [2, 4])


def test_N1_apply_plan_api(tmp_path):
    animate = importlib.import_module("deckkit.animate")
    src = anim_deck(tmp_path / "in.pptx")
    before = md5_file(src)
    out = tmp_path / "api.pptx"
    animate.apply_plan(str(src), plan_for(src), str(out))
    assert md5_file(src) == before
    check_package(out)
    assert_only_planned_changed(src, out, [2, 4])


def test_N2_spids_exist_and_ctn_unique(deck, tmp_path):
    src = anim_deck(tmp_path / "in.pptx")
    out = run_animate(deck, tmp_path, src, plan_for(src))
    for n in (2, 4):
        xml = zipfile.ZipFile(out).read(slide_partname(out, n))
        spids = timing_spids(xml)
        assert spids, f"slide {n} has no animation targets"
        assert set(spids) <= set(cnvpr_ids(xml))
        c = ctn_ids(xml)
        assert len(c) == len(set(c)), f"duplicate cTn ids on slide {n}"
    xml2 = zipfile.ZipFile(out).read(slide_partname(out, 2))
    assert set(map(str, ids(src, 2, "ExtraA", "ExtraB", "Body 2"))) <= set(timing_spids(xml2))


def test_N2_builds_are_after_previous(deck, tmp_path):
    src = anim_deck(tmp_path / "in.pptx")
    out = run_animate(deck, tmp_path, src, plan_for(src))
    root = etree.fromstring(zipfile.ZipFile(out).read(slide_partname(out, 2)))
    kinds = {c.get("nodeType") for c in root.iter(f"{{{NS['p']}}}cTn") if c.get("nodeType")}
    assert "clickEffect" not in kinds
    assert "afterEffect" in kinds or "withEffect" in kinds


def test_N2_sld_child_order_valid(deck, tmp_path):
    src = anim_deck(tmp_path / "in.pptx")
    out = run_animate(deck, tmp_path, src, plan_for(src))
    order = ["cSld", "clrMapOvr", "transition", "timing", "extLst"]
    for n in (2, 4):
        root = etree.fromstring(zipfile.ZipFile(out).read(slide_partname(out, n)))
        tags = [etree.QName(c).localname for c in root]
        assert tags.count("timing") == 1 and tags.count("transition") <= 1, tags
        assert tags == sorted(tags, key=order.index), tags


@pytest.mark.parametrize("bad", [99999, "TEST_MOCK_name"])
def test_N2_unknown_shape_refused(deck, tmp_path, bad):
    src = anim_deck(tmp_path / "in.pptx")
    plan = {"slides": {2: {"builds": [{"shapes": [bad]}]}}}
    outdir = tmp_path / "o"
    outdir.mkdir()
    before = snapshot(tmp_path)
    r = deck("animate", src, write_yaml(tmp_path / "bad.yaml", plan), "-o", outdir / "out.pptx")
    assert r.rc != 0, r
    assert list(outdir.iterdir()) == []
    after = snapshot(tmp_path)
    after.pop("bad.yaml", None)
    before.pop("bad.yaml", None)
    assert after == before


def test_N2_unknown_slide_refused(deck, tmp_path):
    src = anim_deck(tmp_path / "in.pptx")
    out = tmp_path / "out.pptx"
    r = deck("animate", src, write_yaml(tmp_path / "bad.yaml",
                                        {"slides": {9: {"builds": [{"shapes": [2]}]}}}), "-o", out)
    assert r.rc != 0 and not out.exists()


def test_N3_idempotent(deck, tmp_path):
    src = anim_deck(tmp_path / "in.pptx")
    plan = plan_for(src)
    once = run_animate(deck, tmp_path, src, plan, "once.pptx")
    twice = run_animate(deck, tmp_path, once, plan, "twice.pptx")
    _, a = zip_infos(once)
    _, b = zip_infos(twice)
    for n in (1, 2, 3, 4):
        part = slide_partname(once, n)
        assert a[part] == b[part], f"slide {n} differs on re-run"


def test_N4_planned_slide_without_transition_keeps_it(deck, tmp_path):
    src = anim_deck(tmp_path / "in.pptx")
    out = run_animate(deck, tmp_path, src, plan_for(src, with_transition=False))

    def transition(path):
        root = etree.fromstring(zipfile.ZipFile(path).read(slide_partname(path, 2)))
        el = root.find("p:transition", NS)
        assert el is not None
        return etree.tostring(el, method="c14n", exclusive=True)
    assert transition(out) == transition(src)
    assert timing_spids(zipfile.ZipFile(out).read(slide_partname(out, 2)))
