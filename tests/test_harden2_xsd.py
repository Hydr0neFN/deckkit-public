"""Hardening H18: `deck check --xsd` validates slide/layout/master XML against the ECMA-376
transitional schemas and reports only errors that are new vs. a baseline deck.

Assumed interface: `deck check OUT.pptx --xsd
[--baseline IN.pptx] [--json]`; without --baseline every schema error counts; exit 1 on findings.
The schemas are not vendored yet, so every test here fails until they are.
"""
import pytest
from pptx import Presentation

from conftest import (NS, add_pagenum_box, build_basic_deck, build_picture_deck,
                      build_rich_deck, make_png, md5_file, new_prs, set_title, write_spec)
from test_harden2_common import cli, read_member, rewrite_zip, xml_edit  # noqa: F401

S1, S2 = "ppt/slides/slide1.xml", "ppt/slides/slide2.xml"
LAYOUT1, MASTER1 = "ppt/slideLayouts/slideLayout1.xml", "ppt/slideMasters/slideMaster1.xml"


def xsd(cli, path, *extra):
    return cli("check", path, "--xsd", "--json", *extra)


def _bogus_attr(root):
    """Schema error python-pptx tolerates: unknown attribute on the first shape's p:cNvPr."""
    root.findall(".//p:cNvPr", NS)[1].set("TEST_MOCK_bogus", "1")


def _missing_required(root):
    """Schema error: a:off without its required y attribute."""
    off = root.find(".//a:off", NS)
    del off.attrib["y"]


def noisy(src, dst, members=(S2,), fn=_bogus_attr):
    return rewrite_zip(src, dst, edit={m: xml_edit(fn) for m in members})


# --------------------------------------------------------------------------- plain decks

def test_H18_clean_deck_passes(cli, tmp_path):
    """H18: a python-pptx deck validates against the schemas (exit 0)."""
    src = build_basic_deck(tmp_path / "in.pptx", n=3)
    before = md5_file(src)
    r = xsd(cli, src)
    assert r.rc == 0, r
    assert md5_file(src) == before


def test_H18_rich_deck_passes(cli, tmp_path):
    """H18: bullets, table, picture, chart and group slides validate."""
    src = build_rich_deck(tmp_path / "rich.pptx", make_png(tmp_path / "img.png", 400, 300))
    r = xsd(cli, src)
    assert r.rc == 0, r


@pytest.mark.parametrize("member,fn", [(S1, _bogus_attr), (S1, _missing_required),
                                       (LAYOUT1, _bogus_attr), (MASTER1, _bogus_attr)],
                         ids=["slide_attr", "slide_required", "layout", "master"])
def test_H18_schema_error_reported(cli, tmp_path, member, fn):
    """H18: a schema error in slide / layout / master XML -> exit 1, the finding names the part."""
    src = build_basic_deck(tmp_path / "in.pptx", n=2)
    bad = noisy(src, tmp_path / "bad.pptx", members=(member,), fn=fn)
    r = xsd(cli, bad)
    assert r.rc == 1, r
    assert member.rsplit("/", 1)[-1] in r.out + r.err, r
    assert "Traceback (most recent call last)" not in r.err


def test_H18_without_xsd_flag_no_schema_findings(cli, tmp_path):
    """H18: plain `deck check` (no --xsd) does not report schema-only errors."""
    src = build_basic_deck(tmp_path / "in.pptx", n=2)
    bad = noisy(src, tmp_path / "bad.pptx", members=(S1,))
    assert xsd(cli, bad).rc == 1
    r = cli("check", bad, "--json")
    assert r.rc == 0, r


# --------------------------------------------------------------------------- baseline

def test_H18_baseline_preexisting_noise_passes(cli, tmp_path):
    """H18: errors already present in the baseline deck are not reported (exit 0)."""
    src = build_basic_deck(tmp_path / "in.pptx", n=3)
    base = noisy(src, tmp_path / "base.pptx", members=(S2,))
    out = tmp_path / "out.pptx"
    spec = write_spec(tmp_path / "spec.yaml",
                      [{"op": "set_text", "slide": 1, "shape": "title", "text": "TEST_MOCK new"}])
    r = cli("apply", base, spec, "-o", out)
    assert r.rc == 0 and out.exists(), r
    assert b"TEST_MOCK_bogus" in read_member(out, S2), "fixture: noise must survive apply"
    r = xsd(cli, out, "--baseline", base)
    assert r.rc == 0, r


def test_H18_baseline_new_error_reported(cli, tmp_path):
    """H18: an error not in the baseline is reported (exit 1), the baseline's own is not."""
    src = build_basic_deck(tmp_path / "in.pptx", n=3)
    base = noisy(src, tmp_path / "base.pptx", members=(S2,))
    worse = noisy(base, tmp_path / "worse.pptx", members=(S1,), fn=_missing_required)
    r = xsd(cli, worse, "--baseline", base)
    assert r.rc == 1, r
    assert "slide1.xml" in r.out + r.err
    assert "slide2.xml" not in r.out, r.out


def test_H18_apply_on_noisy_deck_still_saves(cli, tmp_path):
    """H18: real decks with pre-existing schema noise pass the pre-save check of apply."""
    src = build_basic_deck(tmp_path / "in.pptx", n=3)
    base = noisy(src, tmp_path / "base.pptx", members=(S1, S2, LAYOUT1))
    out = tmp_path / "out.pptx"
    spec = write_spec(tmp_path / "spec.yaml", [
        {"op": "set_text", "slide": 1, "shape": "title", "text": "TEST_MOCK edited"},
        {"op": "duplicate", "slide": 2},
    ])
    r = cli("apply", base, spec, "-o", out)
    assert r.rc == 0 and out.exists(), r
    assert xsd(cli, out, "--baseline", base).rc == 0


# --------------------------------------------------------------------------- acceptance outputs

def _pagenum_deck(path):
    prs = new_prs()
    for k in range(1, 4):
        s = prs.slides.add_slide(prs.slide_layouts[5])
        set_title(s, f"Page slide {k}")
        add_pagenum_box(s, str(k + 4))
    prs.save(str(path))
    return path


OPS = {
    "set_text": [{"op": "set_text", "slide": 1, "shape": "title", "text": "TEST_MOCK x"}],
    "paragraphs": [{"op": "set_text", "slide": 2, "shape": "Body 2",
                    "paragraphs": ["one", {"text": "two", "level": 1, "bold": True}]}],
    "replace": [{"op": "replace", "find": "point one", "replace": "P1"}],
    "notes": [{"op": "notes", "slide": 1, "text": "TEST_MOCK notes"}],
    "order": [{"op": "order", "keep": [3, 1]}],
    "duplicate": [{"op": "duplicate", "slide": 2, "after": 3}],
    "delete": [{"op": "delete", "slides": [2]}],
    "move": [{"op": "move", "slide": 2, "shape": "Body 2", "x": 1.5, "y": 2.5, "w": 4, "h": 2}],
    "font": [{"op": "font", "slide": 2, "shape": "Body 2", "size": 24, "color": "00AA00",
              "bold": True, "name": "Arial"}],
    "image_replace": "IMAGE_REPLACE",
    "image_add": "IMAGE_ADD",
    "import": "IMPORT",
    "add_slide": [{"op": "add_slide", "layout": "Title Only", "after": 1, "title": "Added"}],
    "zorder": [{"op": "zorder", "slide": 2, "shape": "Pic", "to": "back"}],
    "rename": [{"op": "rename", "slide": 2, "shape": "Pic", "name": "TEST_MOCK pic"}],
    "alt_text": [{"op": "alt_text", "slide": 2, "shape": "Pic", "text": "TEST_MOCK alt"}],
    "remove_shape": [{"op": "remove_shape", "slide": 2, "shape": "Pic"}],
    "animate": "ANIMATE",
    "pagenums": "PAGENUMS",
}


@pytest.mark.parametrize("name", list(OPS))
def test_H18_acceptance_outputs_pass(cli, tmp_path, name):
    """H18: outputs of the acceptance fixtures (one per apply op) pass `check --xsd`."""
    a = make_png(tmp_path / "a.png", 400, 300)
    b = make_png(tmp_path / "b.png", 300, 300, color=(30, 30, 200))
    src = build_picture_deck(tmp_path / "in.pptx", a)
    ops = OPS[name]
    if ops == "IMAGE_REPLACE":
        ops = [{"op": "image", "slide": 2, "shape": "Pic", "path": str(b)}]
    elif ops == "IMAGE_ADD":
        ops = [{"op": "image", "slide": 1, "box": [7.0, 2.0, 2.0], "path": str(b)}]
    elif ops == "IMPORT":
        other = build_picture_deck(tmp_path / "other.pptx", b)
        ops = [{"op": "import", "from": str(other), "slides": "2", "at": 2}]
    elif ops == "ANIMATE":
        body = [sh for sh in Presentation(str(src)).slides[1].shapes if sh.name == "Body 2"][0]
        ops = [{"op": "animate", "plan": {"slides": {2: {"transition": "fade", "builds": [
            {"shapes": [body.shape_id], "effect": "wipe", "dir": "left"}]}}}}]
    elif ops == "PAGENUMS":
        src = _pagenum_deck(tmp_path / "pages.pptx")
        ops = [{"op": "pagenums", "rule": "auto"}]
    out = tmp_path / "out.pptx"
    r = cli("apply", src, write_spec(tmp_path / "spec.yaml", ops), "-o", out)
    assert r.rc == 0, r
    r = xsd(cli, out)
    assert r.rc == 0, r
