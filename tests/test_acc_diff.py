"""Acceptance: diff (D1-D3). Asserted on the default text output (schema-free); --json only has
to be valid JSON."""
import re
import shutil

from pptx import Presentation

from conftest import (LAYOUT_TITLE_ONLY, add_textbox, build_basic_deck, find_json, members,
                      set_title)

SLIDE_MEMBER = re.compile(r"ppt/slides/slide(\d+)\.xml")


def diff_lines(text):
    return [l for l in text.splitlines()
            if l[:1] in "+-" and not l.startswith(("+++", "---"))]


def test_D1_identical(deck, tmp_path):
    a = build_basic_deck(tmp_path / "a.pptx", n=4)
    b = tmp_path / "b.pptx"
    shutil.copyfile(a, b)
    r = deck("diff", a, b)
    assert r.rc == 0, r
    assert diff_lines(r.out) == [], r.out
    assert "ppt/" not in r.out
    for k in range(1, 5):
        assert f"Body {k} point one" not in r.out


def test_D1_identical_json(deck, tmp_path):
    a = build_basic_deck(tmp_path / "a.pptx", n=2)
    b = tmp_path / "b.pptx"
    shutil.copyfile(a, b)
    r = deck("diff", a, b, "--json")
    assert r.rc == 0, r
    find_json(r.out)


def test_D2_single_text_edit(deck, tmp_path):
    a = build_basic_deck(tmp_path / "a.pptx", n=5)
    prs = Presentation(str(a))
    body = [sh for sh in prs.slides[2].shapes if sh.name == "Body 3"][0]
    body.text_frame.paragraphs[0].runs[0].text = "Edited ZETA line"
    b = tmp_path / "b.pptx"
    prs.save(str(b))
    ma, mb = members(a), members(b)
    assert {n for n in ma if ma[n] != mb.get(n)} == {"ppt/slides/slide3.xml"}, "fixture drift"

    r = deck("diff", a, b)
    assert r.rc in (0, 1), r
    dl = diff_lines(r.out)
    assert any(l.startswith("-") and "Body 3 point one" in l for l in dl), r.out
    assert any(l.startswith("+") and "Edited ZETA line" in l for l in dl), r.out
    assert set(SLIDE_MEMBER.findall(r.out)) == {"3"}, r.out
    for k in (1, 2, 4, 5):
        assert f"title{k}word" not in r.out and f"Body {k} point one" not in r.out, r.out


def test_D3_inserted_slide(deck, tmp_path):
    a = build_basic_deck(tmp_path / "a.pptx", n=4)
    prs = Presentation(str(a))
    s = prs.slides.add_slide(prs.slide_layouts[LAYOUT_TITLE_ONLY])
    set_title(s, "Inserted ZETA")
    add_textbox(s, 0.5, 1.8, 6, 2, ["inserted body"])
    lst = prs.slides._sldIdLst
    el = lst[-1]
    lst.remove(el)
    lst.insert(1, el)
    b = tmp_path / "b.pptx"
    prs.save(str(b))
    assert [x.shapes.title.text for x in Presentation(str(b)).slides][1] == "Inserted ZETA"

    r = deck("diff", a, b)
    assert r.rc in (0, 1), r
    assert "Inserted ZETA" in r.out
    assert re.search(r"\badded\b", r.out, re.I), r.out
    dl = "\n".join(diff_lines(r.out))
    for k in (1, 2, 3, 4):
        assert f"Body {k} point one" not in dl and f"title{k}word" not in dl, r.out
