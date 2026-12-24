"""Hardening H19 (add_slide by exact layout name) and H20 (replace `expect: <n>`)."""
import pytest
from pptx import Presentation
from pptx.util import Inches, Pt

from conftest import (LAYOUT_TITLE_ONLY, add_textbox, build_basic_deck, check_package, md5_file,
                      new_prs, set_title, snapshot, write_spec)
from test_harden2_common import cli  # noqa: F401

RENAMED = "Title Only TEST_MOCK wide"


def apply_ok(cli, tmp_path, src, ops, name="out.pptx"):
    out = tmp_path / name
    r = cli("apply", src, write_spec(tmp_path / f"{name}.yaml", ops), "-o", out)
    assert r.rc == 0, r
    check_package(out)
    return out, r


def apply_fails(cli, tmp_path, src, ops, *extra):
    outdir = tmp_path / "outdir"
    outdir.mkdir(exist_ok=True)
    before = md5_file(src)
    out = outdir / "out.pptx"
    r = cli("apply", src, write_spec(tmp_path / "bad.yaml", ops), "-o", out, *extra)
    assert r.rc not in (0, None), r
    assert "Traceback (most recent call last)" not in r.err, r.err
    assert not out.exists()
    assert list(outdir.iterdir()) == [], "temp/partial files left next to -o"
    assert md5_file(src) == before
    return r


# --------------------------------------------------------------------------- H19

def layout_deck(path):
    """basic 2-slide deck whose 'Blank' layout is renamed 'Title Only TEST_MOCK wide'
    (an exact name that has another layout name as prefix)."""
    prs = new_prs()
    blank = [lo for lo in prs.slide_layouts if lo.name == "Blank"][0]
    blank.name = RENAMED
    for k in (1, 2):
        s = prs.slides.add_slide(prs.slide_layouts[LAYOUT_TITLE_ONLY])
        set_title(s, f"Slide {k}")
    prs.save(str(path))
    return path


@pytest.mark.parametrize("name", ["Title Only", RENAMED, "Comparison"])
def test_H19_add_slide_exact_layout_name(cli, tmp_path, name):
    """H19: layout "<name>" picks the layout with exactly that name, also when another layout's
    name starts with it."""
    src = layout_deck(tmp_path / "in.pptx")
    out, _ = apply_ok(cli, tmp_path, src, [{"op": "add_slide", "layout": name, "after": 1}])
    prs = Presentation(str(out))
    assert len(prs.slides) == 3
    assert prs.slides[1].slide_layout.name == name
    assert prs.slides[0].shapes.title.text == "Slide 1"
    assert prs.slides[2].shapes.title.text == "Slide 2"


def test_H19_add_slide_current_index_form_still_works(cli, tmp_path):
    """H19: the existing (index) form stays accepted."""
    src = layout_deck(tmp_path / "in.pptx")
    out, _ = apply_ok(cli, tmp_path, src, [{"op": "add_slide", "layout": 1, "after": 2}])
    assert len(Presentation(str(out)).slides) == 3


@pytest.mark.parametrize("bad", ["TEST_MOCK no such layout", "Blank"])
def test_H19_unknown_layout_lists_available_names(cli, tmp_path, bad):
    """H19: unknown layout name -> nonzero, no output, message lists every layout name of the
    deck (here 'Blank' no longer exists: it was renamed)."""
    src = layout_deck(tmp_path / "in.pptx")
    r = apply_fails(cli, tmp_path, src, [{"op": "add_slide", "layout": bad}])
    msg = r.out + r.err
    names = [lo.name for lo in Presentation(str(src)).slide_layouts]
    missing = [n for n in names if n not in msg]
    assert not missing, f"layout names not listed: {missing}\n{msg}"


def test_H19_unknown_layout_dry_run_fails(cli, tmp_path):
    """H19: --dry-run with an unknown layout name also exits nonzero, listing names, no files."""
    src = layout_deck(tmp_path / "in.pptx")
    r = apply_fails(cli, tmp_path, src, [{"op": "add_slide", "layout": "TEST_MOCK nope"}],
                    "--dry-run")
    assert RENAMED in r.out + r.err


# --------------------------------------------------------------------------- H20

def replace_deck(path):
    """build_basic_deck(3) + slide 1 textbox 'Twice' ("aa TEST_MOCK aa") and 'Split' whose
    runs are "Batt" + "ery bank"."""
    build_basic_deck(path, n=3)
    prs = Presentation(str(path))
    s = prs.slides[0]
    add_textbox(s, 7.0, 1.8, 2.5, 1.0, ["aa TEST_MOCK aa"], name="Twice")
    tb = s.shapes.add_textbox(Inches(7.0), Inches(3.0), Inches(2.5), Inches(1.0))
    tb.name = "Split"
    p = tb.text_frame.paragraphs[0]
    for text in ("Batt", "ery bank"):
        r = p.add_run()
        r.text, r.font.size = text, Pt(18)
    prs.save(str(path))
    return path


def _texts(path):
    return [sh.text_frame.text for s in Presentation(str(path)).slides for sh in s.shapes
            if sh.has_text_frame]


@pytest.mark.parametrize("op,count", [
    ({"find": "point one", "replace": "P1"}, 3),
    ({"find": "point one", "replace": "P1", "slides": [1, 2]}, 2),
    ({"find": "point one", "replace": "P1", "slides": "2-3"}, 2),
    ({"find": "point", "replace": "pt", "slides": [1]}, 2),
    ({"find": "aa", "replace": "bb"}, 2),
    ({"find": "Battery", "replace": "Accu"}, 1),
    ({"find": r"title\dword", "replace": "T", "regex": True}, 3),
], ids=["deck", "slides_list", "slides_range", "two_paragraphs", "same_paragraph", "split_runs",
        "regex"])
def test_H20_expect_matches_applies(cli, tmp_path, op, count):
    """H20: expect equal to the number of matches on the targeted slides -> applied."""
    src = replace_deck(tmp_path / "in.pptx")
    out, _ = apply_ok(cli, tmp_path, src, [dict(op="replace", expect=count, **op)])
    texts = " | ".join(_texts(out))
    assert op["replace"] in texts
    if not op.get("regex") and "slides" not in op:
        assert op["find"] not in texts, texts


@pytest.mark.parametrize("op,wrong", [
    ({"find": "point one", "replace": "P1"}, 2),
    ({"find": "point one", "replace": "P1"}, 4),
    ({"find": "point one", "replace": "P1", "slides": [1, 2]}, 3),
    ({"find": "aa", "replace": "bb"}, 1),
    ({"find": "Battery", "replace": "Accu"}, 2),
    ({"find": r"title\dword", "replace": "T", "regex": True}, 1),
    ({"find": "TEST_MOCK absent needle", "replace": "x"}, 1),
], ids=["fewer", "more", "slides_scope", "same_paragraph", "split_runs", "regex", "absent"])
def test_H20_expect_mismatch_no_output(cli, tmp_path, op, wrong):
    """H20: needle matches a different number of times -> nonzero exit, no output."""
    src = replace_deck(tmp_path / "in.pptx")
    r = apply_fails(cli, tmp_path, src, [dict(op="replace", expect=wrong, **op)])
    assert str(wrong) in r.out + r.err or "expect" in (r.out + r.err).lower(), r


def test_H20_expect_mismatch_after_earlier_op_atomic(cli, tmp_path):
    """H20: a mismatch after an earlier successful op still writes nothing."""
    src = replace_deck(tmp_path / "in.pptx")
    apply_fails(cli, tmp_path, src, [
        {"op": "set_text", "slide": 2, "shape": "title", "text": "TEST_MOCK first"},
        {"op": "replace", "find": "point one", "replace": "P1", "expect": 5},
    ])


def test_H20_expect_counts_deck_as_of_that_op(cli, tmp_path):
    """H20: matches are counted on the deck as it is at that op (after a delete: 2 left)."""
    src = replace_deck(tmp_path / "in.pptx")
    out, _ = apply_ok(cli, tmp_path, src, [
        {"op": "delete", "slides": [3]},
        {"op": "replace", "find": "point one", "replace": "P1", "expect": 2},
    ])
    assert len(Presentation(str(out)).slides) == 2


def test_H20_expect_mismatch_dry_run(cli, tmp_path):
    """H20: --dry-run with a mismatching expect exits nonzero and writes nothing."""
    src = replace_deck(tmp_path / "in.pptx")
    spec = write_spec(tmp_path / "spec.yaml",
                      [{"op": "replace", "find": "point one", "replace": "P1", "expect": 7}])
    before = snapshot(tmp_path)
    r = cli("apply", src, spec, "-o", tmp_path / "out.pptx", "--dry-run")
    assert r.rc not in (0, None), r
    assert snapshot(tmp_path) == before


@pytest.mark.parametrize("bad", [-1, "two", 1.5], ids=["negative", "string", "float"])
def test_H20_expect_invalid_value_refused(cli, tmp_path, bad):
    """H20 (misuse): expect that is not a count (negative, text, fraction) -> nonzero exit, no output."""
    src = replace_deck(tmp_path / "in.pptx")
    apply_fails(cli, tmp_path, src, [{"op": "replace", "find": "point one", "replace": "P1",
                                      "expect": bad}])


def test_H20_without_expect_unchanged(cli, tmp_path):
    """H20 (boundary): no expect key -> replace behaves as before (all 3 matches replaced)."""
    src = replace_deck(tmp_path / "in.pptx")
    out, _ = apply_ok(cli, tmp_path, src, [{"op": "replace", "find": "point one", "replace": "P1"}])
    assert sum(t.count("P1") for t in _texts(out)) == 3
