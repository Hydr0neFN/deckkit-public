"""animate: `transition: morph` and `click: true` builds (added 2026-11-11, W46 deck)."""
import zipfile

import pytest
from lxml import etree
from test_acc_animate import NS, anim_deck, ids, run_animate, write_yaml

P159 = b"http://schemas.microsoft.com/office/powerpoint/2015/09/main"


def slide_xml(path, n):
    with zipfile.ZipFile(path) as z:
        return z.read(f"ppt/slides/slide{n}.xml")


def test_morph_transition_with_fade_fallback(deck, tmp_path):
    src = anim_deck(tmp_path / "in.pptx")
    out = run_animate(deck, tmp_path, src,
                      {"slides": {2: {"transition": "morph", "dur": 1.2}}})
    raw = slide_xml(out, 2)
    assert P159 in raw and b'<p159:morph option="byObject"/>' in raw
    assert b"<mc:Fallback>" in raw and b"<p:fade/>" in raw
    assert raw.count(b"<p:push") == 0  # old transition replaced
    assert b'p14:dur="1200"' in raw
    assert raw.count(b'spd="slow"') == 2  # the morph and its fallback
    again = run_animate(deck, tmp_path, out, {"slides": {2: {"transition": "fade"}}}, "again.pptx")
    raw = slide_xml(again, 2)
    assert b"AlternateContent" not in raw and raw.count(b"<p:transition") == 1


def test_click_build_starts_new_click_group(deck, tmp_path):
    src = anim_deck(tmp_path / "in.pptx")
    a, b = ids(src, 2, "ExtraA", "ExtraB")
    plan = {"slides": {2: {"builds": [{"shapes": [a]}, {"shapes": [b], "click": True}]}}}
    raw = slide_xml(run_animate(deck, tmp_path, src, plan), 2)
    assert raw.count(b'nodeType="afterEffect"') == 1
    assert raw.count(b'nodeType="clickEffect"') == 1
    # group 1 starts after the transition (onBegin), group 2 waits for a click only
    assert raw.count(b'evt="onBegin"') == 1
    assert raw.count(b'<p:cond delay="indefinite"/>') == 2
    # the clock of the build starts at 0 again in the second group
    inner = etree.fromstring(raw).xpath('//p:cTn[@nodeType="clickEffect"]/ancestor::p:cTn[1]/p:stCondLst/p:cond', namespaces=NS)
    assert [c.get("delay") for c in inner] == ["0"]


def test_first_build_click_waits(deck, tmp_path):
    src = anim_deck(tmp_path / "in.pptx")
    (a,) = ids(src, 2, "ExtraA")
    raw = slide_xml(run_animate(deck, tmp_path, src,
                                {"slides": {2: {"builds": [{"shapes": [a], "click": True}]}}}), 2)
    assert b'evt="onBegin"' not in raw and b'nodeType="clickEffect"' in raw


@pytest.mark.parametrize("bad", ["false", "yes", 1, None])
def test_click_must_be_a_bool(deck, tmp_path, bad):
    src = anim_deck(tmp_path / "in.pptx")
    (a,) = ids(src, 2, "ExtraA")
    out = tmp_path / "out.pptx"
    plan = {"slides": {2: {"builds": [{"shapes": [a], "click": bad}]}}}
    r = deck("animate", src, write_yaml(tmp_path / "bad.yaml", plan), "-o", out)
    assert r.rc != 0 and not out.exists()
    assert "`click` must be true or false" in r.out + r.err, r
