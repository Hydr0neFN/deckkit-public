"""Acceptance: apply (A1-A12, A14-A16; A13 pending)."""
import posixpath
import zipfile

import pytest
from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.util import Inches, Pt

from conftest import (EMU_IN, LAYOUT_TITLE_ONLY, NS, add_basic_slide, add_pagenum_box,
                      add_textbox, build_basic_deck, build_picture_deck, check_package, cnvpr_ids,
                      inject_xml, make_png, md5_file, members, new_prs, set_notes, set_title,
                      shape_by_name, slide_xml, snapshot, timing_spids, write_spec, write_yaml)


# --------------------------------------------------------------------------- helpers

def apply_ok(deck, tmp_path, src, ops, name="out.pptx"):
    out = tmp_path / name
    r = deck("apply", src, write_spec(tmp_path / f"{name}.spec.yaml", ops), "-o", out)
    assert r.rc == 0, r
    check_package(out)
    return out


def apply_fails(deck, tmp_path, src, ops):
    outdir = tmp_path / "outdir"
    outdir.mkdir(exist_ok=True)
    before_src = md5_file(src)
    out = outdir / "out.pptx"
    r = deck("apply", src, write_spec(tmp_path / "bad.spec.yaml", ops), "-o", out)
    assert r.rc != 0, r
    assert not out.exists()
    assert list(outdir.iterdir()) == [], "temp/partial files left next to -o"
    assert md5_file(src) == before_src
    return r


def assert_slides_unchanged(src, out, slides):
    for n in slides:
        assert slide_xml(src, n) == slide_xml(out, n), f"slide {n} XML changed"


def titles(path):
    return [s.shapes.title.text if s.shapes.title is not None else None
            for s in Presentation(str(path)).slides]


def media_count(path, blob):
    return sum(1 for n, b in members(path).items() if n.startswith("ppt/media/") and b == blob)


def pictures(slide):
    return [sh for sh in slide.shapes if sh.shape_type == MSO_SHAPE_TYPE.PICTURE]


def cnvpr_attr(path, n, shape_id, attr):
    root = etree.fromstring(slide_xml(path, n))
    for el in root.iter(f"{{{NS['p']}}}cNvPr"):
        if el.get("id") == str(shape_id):
            return el.get(attr)
    raise KeyError(shape_id)


def runs_fmt_deck(path):
    """Slide 1: title + textbox 'Fmt' with 2 formatted paragraphs (2 runs each)."""
    prs = new_prs()
    s = prs.slides.add_slide(prs.slide_layouts[LAYOUT_TITLE_ONLY])
    set_title(s, "Format slide")
    tb = s.shapes.add_textbox(Inches(0.5), Inches(1.8), Inches(6), Inches(3))
    tb.name = "Fmt"
    tf = tb.text_frame
    spec = [[("Alpha ", 24, True, RGBColor(0xC0, 0, 0)), ("tail", 10, False, None)],
            [("Beta ", 14, False, RGBColor(0, 0, 0xC0)), ("tail", 30, True, None)]]
    for i, runs in enumerate(spec):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        for text, size, bold, color in runs:
            r = p.add_run()
            r.text, r.font.size, r.font.bold = text, Pt(size), bold
            if color:
                r.font.color.rgb = color
    add_basic_slide(prs, 2)
    prs.save(str(path))
    return path


def split_runs_deck(path):
    """Slide 1 textbox 'Split': paragraphs built from explicit runs; slide 2 basic."""
    prs = new_prs()
    s = prs.slides.add_slide(prs.slide_layouts[LAYOUT_TITLE_ONLY])
    set_title(s, "Split slide")
    tb = s.shapes.add_textbox(Inches(0.5), Inches(1.8), Inches(8), Inches(4))
    tb.name = "Split"
    tf = tb.text_frame
    paras = [
        [("Batt", 20, True, False), ("ery bank", 12, False, False)],                 # 0: 2 runs
        [("say Hel", 20, True, False), ("lo Wo", 12, False, False),
         ("rld now", 12, False, True)],                                               # 1: 3 runs
        [("Battery pack", 16, False, False)],                                         # 2: 1 run
        [("Hello", 12, False, False)],                                                # 3
        [("World", 12, False, False)],                                                # 4
        [("Hello World", 12, False, False)],                                          # 5: link
    ]
    for i, runs in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        for text, size, bold, underline in runs:
            r = p.add_run()
            r.text, r.font.size, r.font.bold = text, Pt(size), bold
            if underline:
                r.font.underline = True
            if i == 5:
                r.hyperlink.address = "https://example.com/TEST_MOCK"
    # 6: a field whose text contains the needle
    p = tf.add_paragraph()
    fld = etree.SubElement(p._p, f"{{{NS['a']}}}fld", id="{11111111-2222-3333-4444-555555555555}",
                           type="slidenum")
    etree.SubElement(fld, f"{{{NS['a']}}}rPr", lang="en-US")
    etree.SubElement(fld, f"{{{NS['a']}}}t").text = "Hello World"
    add_basic_slide(prs, 2)
    prs.save(str(path))
    return path


def split_paras(path):
    s = Presentation(str(path)).slides[0]
    return shape_by_name(s, "Split").text_frame.paragraphs


def para_text(p):
    root = p._p
    return "".join(t.text or "" for t in root.iter(f"{{{NS['a']}}}t"))


# --------------------------------------------------------------------------- A1 per op

def test_A1_set_text(deck, tmp_path):
    src = build_basic_deck(tmp_path / "in.pptx", n=3)
    out = apply_ok(deck, tmp_path, src,
                   [{"op": "set_text", "slide": 2, "shape": "title", "text": "New title"}])
    assert Presentation(str(out)).slides[1].shapes.title.text == "New title"
    assert_slides_unchanged(src, out, [1, 3])


@pytest.mark.parametrize("ref", ["name", "id"])
def test_A1_set_text_shape_refs(deck, tmp_path, ref):
    src = build_basic_deck(tmp_path / "in.pptx", n=3)
    body = shape_by_name(Presentation(str(src)).slides[1], "Body 2")
    shape = "Body 2" if ref == "name" else body.shape_id
    out = apply_ok(deck, tmp_path, src,
                   [{"op": "set_text", "slide": {"title": "title2word"}, "shape": shape,
                     "text": "Replaced body"}])
    s = Presentation(str(out)).slides[1]
    assert shape_by_name(s, "Body 2").text_frame.text == "Replaced body"
    assert_slides_unchanged(src, out, [1, 3])


@pytest.mark.parametrize("slides", [[2], "2"], ids=["list", "string"])
def test_A1_replace_scoped(deck, tmp_path, slides):
    src = build_basic_deck(tmp_path / "in.pptx", n=3)
    out = apply_ok(deck, tmp_path, src,
                   [{"op": "replace", "find": "point one", "replace": "POINT_X", "slides": slides}])
    prs = Presentation(str(out))
    assert "POINT_X" in shape_by_name(prs.slides[1], "Body 2").text_frame.text
    assert_slides_unchanged(src, out, [1, 3])


def test_A1_replace_all_slides_and_regex(deck, tmp_path):
    src = build_basic_deck(tmp_path / "in.pptx", n=3)
    out = apply_ok(deck, tmp_path, src,
                   [{"op": "replace", "find": r"title\dword", "replace": "T", "regex": True}])
    assert titles(out) == ["Slide 1 T", "Slide 2 T", "Slide 3 T"]


@pytest.mark.parametrize("had_notes", [True, False])
def test_A1_notes(deck, tmp_path, had_notes):
    src = build_basic_deck(tmp_path / "in.pptx", n=3, notes=had_notes)
    out = apply_ok(deck, tmp_path, src, [{"op": "notes", "slide": 2, "text": "Fresh notes"}])
    s = Presentation(str(out)).slides[1]
    assert s.has_notes_slide
    assert s.notes_slide.notes_text_frame.text == "Fresh notes"
    assert_slides_unchanged(src, out, [1, 3])


def test_A1_order(deck, tmp_path):
    src = build_basic_deck(tmp_path / "in.pptx", n=4)
    out = apply_ok(deck, tmp_path, src, [{"op": "order", "keep": [3, 1]}])
    assert titles(out) == ["Slide 3 title3word", "Slide 1 title1word"]


def test_A1_duplicate(deck, tmp_path):
    src = build_basic_deck(tmp_path / "in.pptx", n=3)
    out = apply_ok(deck, tmp_path, src, [{"op": "duplicate", "slide": 2, "after": 3}])
    t = titles(out)
    assert t == ["Slide 1 title1word", "Slide 2 title2word", "Slide 3 title3word",
                 "Slide 2 title2word"]
    prs = Presentation(str(out))
    assert shape_by_name(prs.slides[3], "Body 2").text_frame.text == \
        shape_by_name(prs.slides[1], "Body 2").text_frame.text


def test_A1_duplicate_default_after(deck, tmp_path):
    src = build_basic_deck(tmp_path / "in.pptx", n=3)
    out = apply_ok(deck, tmp_path, src, [{"op": "duplicate", "slide": 1}])
    t = titles(out)
    assert len(t) == 4 and t.count("Slide 1 title1word") == 2


def test_A1_delete(deck, tmp_path):
    src = build_basic_deck(tmp_path / "in.pptx", n=4)
    out = apply_ok(deck, tmp_path, src, [{"op": "delete", "slides": [2, 3]}])
    assert titles(out) == ["Slide 1 title1word", "Slide 4 title4word"]


def test_A1_move(deck, tmp_path):
    src = build_basic_deck(tmp_path / "in.pptx", n=3)
    out = apply_ok(deck, tmp_path, src, [
        {"op": "move", "slide": 2, "shape": "Body 2", "x": 1.5, "y": 2.5, "w": 4.0, "h": 2.0},
        {"op": "move", "slide": 2, "shape": "title", "x": 0.75},
    ])
    s_in, s_out = Presentation(str(src)).slides[1], Presentation(str(out)).slides[1]
    b = shape_by_name(s_out, "Body 2")
    for val, emu in ((1.5, b.left), (2.5, b.top), (4.0, b.width), (2.0, b.height)):
        assert abs(emu / EMU_IN - val) < 0.005
    t_in, t_out = s_in.shapes.title, s_out.shapes.title
    assert abs(t_out.left / EMU_IN - 0.75) < 0.005
    assert (t_out.top, t_out.width, t_out.height) == (t_in.top, t_in.width, t_in.height)
    assert_slides_unchanged(src, out, [1, 3])


def test_A1_font_scoped(deck, tmp_path):
    src = build_basic_deck(tmp_path / "in.pptx", n=3)
    out = apply_ok(deck, tmp_path, src, [
        {"op": "font", "slide": 2, "shape": "Body 2", "size": 24, "color": "00AA00",
         "bold": True, "name": "Georgia"}])
    runs = [r for p in shape_by_name(Presentation(str(out)).slides[1], "Body 2")
            .text_frame.paragraphs for r in p.runs]
    assert runs
    for r in runs:
        assert r.font.size == Pt(24)
        assert r.font.bold is True
        assert r.font.name == "Georgia"
        assert r.font.color.rgb == RGBColor(0x00, 0xAA, 0x00)
    assert_slides_unchanged(src, out, [1, 3])


def test_A1_font_deck_wide(deck, tmp_path):
    src = build_basic_deck(tmp_path / "in.pptx", n=3)
    out = apply_ok(deck, tmp_path, src, [{"op": "font", "size": 20}])
    for s in Presentation(str(out)).slides:
        for sh in s.shapes:
            if sh.has_text_frame:
                for p in sh.text_frame.paragraphs:
                    for r in p.runs:
                        assert r.font.size == Pt(20), (sh.name, r.text)


def test_A1_image_replace(deck, tmp_path):
    a = make_png(tmp_path / "a.png", 400, 200)
    b = make_png(tmp_path / "b.png", 400, 200, (10, 10, 200))
    src = build_picture_deck(tmp_path / "in.pptx", a)
    out = apply_ok(deck, tmp_path, src,
                   [{"op": "image", "slide": 2, "shape": "Pic", "path": str(b)}])
    pic = shape_by_name(Presentation(str(out)).slides[1], "Pic")
    assert pic.image.blob == b.read_bytes()
    assert_slides_unchanged(src, out, [1, 3])


def test_A1_image_add_box(deck, tmp_path):
    a = make_png(tmp_path / "a.png", 400, 200)
    src = build_basic_deck(tmp_path / "in.pptx", n=3)
    out = apply_ok(deck, tmp_path, src,
                   [{"op": "image", "slide": 2, "box": [1.0, 2.0, 3.0], "path": str(a)}])
    pics = pictures(Presentation(str(out)).slides[1])
    assert len(pics) == 1
    p = pics[0]
    assert p.image.blob == a.read_bytes()
    for val, emu in ((1.0, p.left), (2.0, p.top), (3.0, p.width), (1.5, p.height)):
        assert abs(emu / EMU_IN - val) < 0.01
    assert_slides_unchanged(src, out, [1, 3])


def import_source(path, title="Imported ALPHA", png=None, wide=False, notes="Imported notes"):
    prs = new_prs(wide)
    s0 = prs.slides.add_slide(prs.slide_layouts[LAYOUT_TITLE_ONLY])
    set_title(s0, "Source first")
    s = prs.slides.add_slide(prs.slide_layouts[LAYOUT_TITLE_ONLY])
    set_title(s, title)
    add_textbox(s, 0.5, 1.8, 5, 2, ["imported body"], name="ImpBody")
    if png:
        s.shapes.add_picture(str(png), Inches(6), Inches(2), width=Inches(2)).name = "ImpPic"
    if notes:
        set_notes(s, notes)
    prs.save(str(path))
    return path


def test_A1_import(deck, tmp_path):
    src = build_basic_deck(tmp_path / "in.pptx", n=3)
    other = import_source(tmp_path / "other.pptx")
    out = apply_ok(deck, tmp_path, src,
                   [{"op": "import", "from": str(other), "slides": "2", "at": 2}])
    t = titles(out)
    assert len(t) == 4 and t.count("Imported ALPHA") == 1
    assert t.index("Imported ALPHA") + 1 in (2, 3), t   # 'at' = before or after slide N
    prs = Presentation(str(out))
    imp = prs.slides[t.index("Imported ALPHA")]
    assert imp.slide_layout.name == "Title Only"
    assert imp.notes_slide.notes_text_frame.text == "Imported notes"
    assert shape_by_name(imp, "ImpBody").text_frame.text == "imported body"


@pytest.mark.parametrize("inline", [True, False], ids=["inline", "plan_file"])
def test_A1_animate(deck, tmp_path, inline):
    src = build_basic_deck(tmp_path / "in.pptx", n=3)
    body = shape_by_name(Presentation(str(src)).slides[1], "Body 2").shape_id
    plan = {"slides": {2: {"builds": [{"shapes": [body], "effect": "wipe", "dir": "left"}]}}}
    if not inline:
        plan = str(write_yaml(tmp_path / "plan.yaml", plan))
    out = apply_ok(deck, tmp_path, src, [{"op": "animate", "plan": plan}])
    assert str(body) in timing_spids(slide_xml(out, 2))
    assert_slides_unchanged(src, out, [1, 3])


# --------------------------------------------------------------------------- A2 set_text format

def test_A2_set_text_keeps_first_run_format(deck, tmp_path):
    src = runs_fmt_deck(tmp_path / "in.pptx")
    out = apply_ok(deck, tmp_path, src, [
        {"op": "set_text", "slide": 1, "shape": "Fmt", "paragraphs": ["First new", "Second new"]}])
    paras = shape_by_name(Presentation(str(out)).slides[0], "Fmt").text_frame.paragraphs
    assert [p.text for p in paras] == ["First new", "Second new"]
    r0 = paras[0].runs[0].font
    assert (r0.size, r0.bold, r0.color.rgb) == (Pt(24), True, RGBColor(0xC0, 0, 0))
    r1 = paras[1].runs[0].font
    assert r1.size == Pt(14) and not r1.bold and r1.color.rgb == RGBColor(0, 0, 0xC0)


def test_A2_set_text_paragraph_dicts(deck, tmp_path):
    src = runs_fmt_deck(tmp_path / "in.pptx")
    out = apply_ok(deck, tmp_path, src, [
        {"op": "set_text", "slide": 1, "shape": "Fmt",
         "paragraphs": [{"text": "Head", "bold": False}, {"text": "Sub", "level": 1, "bold": True}]}])
    paras = shape_by_name(Presentation(str(out)).slides[0], "Fmt").text_frame.paragraphs
    assert [p.text for p in paras] == ["Head", "Sub"]
    assert paras[1].level == 1
    assert all(r.font.bold for r in paras[1].runs)
    assert not any(r.font.bold for r in paras[0].runs)
    assert paras[0].runs[0].font.size == Pt(24)


def test_A2_set_text_single_text_keeps_format(deck, tmp_path):
    src = runs_fmt_deck(tmp_path / "in.pptx")
    out = apply_ok(deck, tmp_path, src,
                   [{"op": "set_text", "slide": 1, "shape": "Fmt", "text": "Only one"}])
    paras = shape_by_name(Presentation(str(out)).slides[0], "Fmt").text_frame.paragraphs
    assert "".join(p.text for p in paras) == "Only one"
    f = paras[0].runs[0].font
    assert (f.size, f.bold) == (Pt(24), True)


# --------------------------------------------------------------------------- A3 / A11 replace

def test_A3_replace_split_runs(deck, tmp_path):
    src = split_runs_deck(tmp_path / "in.pptx")
    out = apply_ok(deck, tmp_path, src,
                   [{"op": "replace", "find": "Battery", "replace": "Accu", "slides": [1]}])
    p0 = split_paras(out)[0]
    assert p0.text == "Accu bank"
    first = [r for r in p0.runs if "Accu" in r.text][0]
    assert first.font.bold is True and first.font.size == Pt(20)
    assert split_paras(out)[2].text == "Accu pack"


def test_A3_replace_never_crosses_paragraphs(deck, tmp_path):
    src = split_runs_deck(tmp_path / "in.pptx")
    out = tmp_path / "out.pptx"
    r = deck("apply", src, write_spec(tmp_path / "s.yaml",
                                      [{"op": "replace", "find": "loWor", "replace": "ZZ"}]),
             "-o", out)
    if r.rc == 0:
        paras = split_paras(out)
        assert (paras[3].text, paras[4].text) == ("Hello", "World")
    else:
        assert not out.exists()


def test_A11_replace_three_runs(deck, tmp_path):
    src = split_runs_deck(tmp_path / "in.pptx")
    out = apply_ok(deck, tmp_path, src,
                   [{"op": "replace", "find": "Hello World", "replace": "Hi Earth"}])
    paras = split_paras(out)
    p1 = paras[1]
    assert p1.text == "say Hi Earth now"
    first = [r for r in p1.runs if "Hi Earth" in r.text]
    assert len(first) == 1 and first[0].text == "say Hi Earth"
    assert first[0].font.bold is True and first[0].font.size == Pt(20)
    tail = [r for r in p1.runs if "now" in r.text]
    assert len(tail) == 1 and tail[0].text == " now"
    assert tail[0].font.underline is True and tail[0].font.size == Pt(12)


def test_A11_hyperlinked_runs_and_fields_untouched(deck, tmp_path):
    src = split_runs_deck(tmp_path / "in.pptx")
    out = apply_ok(deck, tmp_path, src,
                   [{"op": "replace", "find": "Hello World", "replace": "Hi Earth"}])
    paras = split_paras(out)
    assert paras[5].text == "Hello World"
    assert paras[5].runs[0].hyperlink.address == "https://example.com/TEST_MOCK"
    assert para_text(paras[6]) == "Hello World"


# --------------------------------------------------------------------------- A4 failing ops

def _dup_title_deck(path):
    prs = new_prs()
    for t in ("Dup report", "Dup summary", "Other"):
        s = prs.slides.add_slide(prs.slide_layouts[LAYOUT_TITLE_ONLY])
        set_title(s, t)
    prs.save(str(path))
    return path


@pytest.mark.parametrize("op", [
    {"op": "set_text", "slide": 99, "shape": "title", "text": "x"},
    {"op": "set_text", "slide": 0, "shape": "title", "text": "x"},
    {"op": "set_text", "slide": 1, "shape": "TEST_MOCK no such shape", "text": "x"},
    {"op": "set_text", "slide": 1, "shape": 9999, "text": "x"},
    {"op": "set_text", "slide": {"title": "Dup"}, "shape": "title", "text": "x"},
    {"op": "set_text", "slide": {"title": "TEST_MOCK missing"}, "shape": "title", "text": "x"},
    {"op": "TEST_MOCK_bogus_op", "slide": 1},
    {"op": "move", "slide": 1, "shape": "title", "x": "left"},
    {"op": "order", "keep": [1, 7]},
    {"op": "delete", "slides": [5]},
    {"op": "add_slide", "layout": "TEST_MOCK no layout"},
    {"op": "image", "slide": 1, "box": [1, 1, 2], "path": "TEST_MOCK_missing.png"},
], ids=["slide99", "slide0", "shape_name", "shape_id", "ambiguous_title", "missing_title",
        "unknown_op", "bad_value", "order_ref", "delete_ref", "layout", "image_path"])
def test_A4_failing_op_no_output(deck, tmp_path, op):
    src = _dup_title_deck(tmp_path / "in.pptx")
    apply_fails(deck, tmp_path, src, [op])


def test_A4_malformed_spec(deck, tmp_path):
    src = _dup_title_deck(tmp_path / "in.pptx")
    spec = tmp_path / "bad.yaml"
    spec.write_text("ops: [ {op: set_text, slide: 1\n")
    out = tmp_path / "out.pptx"
    r = deck("apply", src, spec, "-o", out)
    assert r.rc != 0 and not out.exists()


# --------------------------------------------------------------------------- A5 dry-run

def test_A5_dry_run_writes_nothing(deck, tmp_path):
    src = build_basic_deck(tmp_path / "in.pptx", n=3)
    spec = write_spec(tmp_path / "spec.yaml", [
        {"op": "set_text", "slide": 1, "shape": "title", "text": "X"},
        {"op": "notes", "slide": 2, "text": "N"},
        {"op": "delete", "slides": [3]},
    ])
    before = snapshot(tmp_path)
    r = deck("apply", src, spec, "-o", tmp_path / "out.pptx", "--dry-run")
    assert r.rc == 0, r
    assert snapshot(tmp_path) == before
    assert len([l for l in r.out.splitlines() if l.strip()]) == 3, r.out


# --------------------------------------------------------------------------- A6 pictures

def test_A6_duplicate_picture(deck, tmp_path):
    png = make_png(tmp_path / "a.png", 400, 200)
    src = build_picture_deck(tmp_path / "in.pptx", png)
    out = apply_ok(deck, tmp_path, src, [{"op": "duplicate", "slide": 2, "after": 3}])
    prs = Presentation(str(out))
    new = prs.slides[3]
    assert shape_by_name(new, "Pic").image.blob == png.read_bytes()
    assert new.notes_slide.notes_text_frame.text == "Speaker notes 2"
    ids = cnvpr_ids(slide_xml(out, 4))
    assert len(ids) == len(set(ids))
    assert media_count(out, png.read_bytes()) == 1


def test_A6_image_replace_bytes(deck, tmp_path):
    a = make_png(tmp_path / "a.png", 400, 200)
    b = make_png(tmp_path / "b.png", 200, 400, (0, 120, 0))
    src = build_picture_deck(tmp_path / "in.pptx", a)
    out = apply_ok(deck, tmp_path, src, [{"op": "image", "slide": 2, "shape": "Pic",
                                          "path": str(b)}])
    assert shape_by_name(Presentation(str(out)).slides[1], "Pic").image.blob == b.read_bytes()


def test_A6_import_picture_and_twice(deck, tmp_path):
    png = make_png(tmp_path / "i.png", 320, 240, (90, 0, 90))
    src = build_basic_deck(tmp_path / "in.pptx", n=3)
    other = import_source(tmp_path / "other.pptx", png=png)
    out = apply_ok(deck, tmp_path, src, [
        {"op": "import", "from": str(other), "slides": "2", "at": 2},
        {"op": "import", "from": str(other), "slides": "2", "at": 4},
    ])
    prs = Presentation(str(out))
    imported = [s for s in prs.slides if s.shapes.title.text == "Imported ALPHA"]
    assert len(prs.slides) == 5 and len(imported) == 2
    for s in imported:
        assert shape_by_name(s, "ImpPic").image.blob == png.read_bytes()
        assert s.notes_slide.notes_text_frame.text == "Imported notes"
    assert len({s.part.partname for s in prs.slides}) == 5
    assert media_count(out, png.read_bytes()) == 1
    for n in range(1, 6):
        ids = cnvpr_ids(slide_xml(out, n))
        assert len(ids) == len(set(ids)), f"duplicate cNvPr ids on slide {n}"


# --------------------------------------------------------------------------- A7 orphans

def assert_no_orphans(path):
    m = members(path)
    slides = {n for n in m if posixpath.dirname(n) == "ppt/slides" and n.endswith(".xml")}
    rels = etree.fromstring(m["ppt/_rels/presentation.xml.rels"])
    slide_t = {posixpath.normpath(posixpath.join("ppt", r.get("Target")))
               for r in rels.findall("pr:Relationship", NS) if r.get("Type").endswith("/slide")}
    assert slides == slide_t, f"orphaned or missing slide parts: {slides ^ slide_t}"
    assert len(slide_t) == len(Presentation(str(path)).slides)
    notes = {n for n in m if posixpath.dirname(n) == "ppt/notesSlides" and n.endswith(".xml")}
    referenced = set()
    for s in slides:
        rp = posixpath.join("ppt/slides/_rels", posixpath.basename(s) + ".rels")
        if rp in m:
            for r in etree.fromstring(m[rp]).findall("pr:Relationship", NS):
                if r.get("Type").endswith("/notesSlide"):
                    referenced.add(posixpath.normpath(posixpath.join("ppt/slides", r.get("Target"))))
    assert notes <= referenced, f"orphaned notes slides: {notes - referenced}"
    ct = etree.fromstring(m["[Content_Types].xml"])
    for o in ct:
        pn = o.get("PartName")
        if pn:
            assert pn.lstrip("/") in m, f"content-type override for missing part {pn}"


def test_A7_order_no_orphans(deck, tmp_path):
    src = build_basic_deck(tmp_path / "in.pptx", n=4)
    out = apply_ok(deck, tmp_path, src, [{"op": "order", "keep": [3, 1]}])
    assert_no_orphans(out)


def test_A7_delete_no_orphans(deck, tmp_path):
    src = build_basic_deck(tmp_path / "in.pptx", n=4)
    out = apply_ok(deck, tmp_path, src, [{"op": "delete", "slides": [2, 3]}])
    assert_no_orphans(out)


# --------------------------------------------------------------------------- A8 / A16 pagenums

def pagenum_deck(path, texts):
    """One slide per entry; entry = str (box text), None (no box) or list of str (several boxes,
    all at x=9.0, bottom area)."""
    prs = new_prs()
    for k, t in enumerate(texts, 1):
        s = add_basic_slide(prs, k, notes=False)
        boxes = [] if t is None else ([t] if isinstance(t, str) else t)
        for j, txt in enumerate(boxes):
            add_pagenum_box(s, txt, y=7.0 - 0.45 * j, name=f"PN {k}.{j}")
    prs.save(str(path))
    return path


def pn_texts(path):
    out = []
    for s in Presentation(str(path)).slides:
        boxes = [sh for sh in s.shapes if sh.name.startswith("PN ")]
        out.append(boxes[0].text_frame.text if boxes else None)
    return out


def test_A8_pagenums_auto(deck, tmp_path):
    src = pagenum_deck(tmp_path / "in.pptx", ["7", "3", "12", "1", "9"])
    out = apply_ok(deck, tmp_path, src, [{"op": "pagenums", "rule": "auto"}])
    assert pn_texts(out) == ["1", "2", "3", "4", "5"]


def test_A8_pagenums_start(deck, tmp_path):
    src = pagenum_deck(tmp_path / "in.pptx", ["7", "3", "12", "1", "9"])
    out = apply_ok(deck, tmp_path, src, [{"op": "pagenums", "rule": "auto", "start": 3}])
    assert pn_texts(out) == ["3", "4", "5", "6", "7"]


def test_A8_pagenums_explicit_rule(deck, tmp_path):
    src = pagenum_deck(tmp_path / "in.pptx", ["7", "3", "12"])
    out = apply_ok(deck, tmp_path, src,
                   [{"op": "pagenums", "rule": {"left_in": 9.0, "tol_in": 0.05}}])
    assert pn_texts(out) == ["1", "2", "3"]


def test_A8_pagenums_skip_keeps_skipped_box(deck, tmp_path):
    src = pagenum_deck(tmp_path / "in.pptx", ["7", "3", "12", "1", "99"])
    out = apply_ok(deck, tmp_path, src, [{"op": "pagenums", "rule": "auto", "skip": [5]}])
    assert pn_texts(out) == ["1", "2", "3", "4", "99"]


def test_A8_pagenums_skip_slide_without_box(deck, tmp_path):
    src = pagenum_deck(tmp_path / "in.pptx", ["7", "3", None, "1", "9"])
    out = apply_ok(deck, tmp_path, src, [{"op": "pagenums", "rule": "auto", "skip": [3]}])
    t = pn_texts(out)
    assert t[:3] == ["1", "2", None]
    assert int(t[3]) < int(t[4])


def test_A8_pagenums_skip_refers_to_numbers_after_earlier_ops(deck, tmp_path):
    # after deleting slide 1, the box-less original slide 5 is slide 4
    src = pagenum_deck(tmp_path / "in.pptx", ["1", "2", "3", "4", None])
    out = apply_ok(deck, tmp_path, src, [{"op": "delete", "slides": [1]},
                                         {"op": "pagenums", "rule": "auto", "skip": [4]}])
    assert pn_texts(out)[:3] == ["1", "2", "3"]


@pytest.mark.parametrize("texts", [["1", "2", None, "4"], ["1", ["2", "5"], "3"]],
                         ids=["missing_box", "two_boxes"])
def test_A8_pagenums_refuses_ambiguous(deck, tmp_path, texts):
    src = pagenum_deck(tmp_path / "in.pptx", texts)
    apply_fails(deck, tmp_path, src, [{"op": "pagenums", "rule": "auto"}])


def test_A16_pagenums_ignores_year_tables_groups(deck, tmp_path):
    prs = new_prs()
    for k in range(1, 4):
        s = add_basic_slide(prs, k, notes=False)
        add_pagenum_box(s, str(10 + k), name=f"PN {k}")
    s1, s2, s3 = prs.slides
    grp = s1.shapes.add_group_shape()
    g = grp.shapes.add_textbox(Inches(9.0), Inches(6.5), Inches(0.6), Inches(0.35))
    g.text_frame.text = "8"
    g.name = "GroupDigit"
    add_textbox(s2, 9.0, 6.5, 0.6, 0.35, ["2024"], name="Year bottom")
    add_textbox(s2, 0.5, 5.0, 3.0, 0.5, ["2024"], name="Year body")
    tbl = s3.shapes.add_table(1, 1, Inches(9.0), Inches(6.3), Inches(0.6), Inches(0.35))
    tbl.name = "DigitTable"
    tbl.table.cell(0, 0).text = "7"
    src = tmp_path / "in.pptx"
    prs.save(str(src))
    out = apply_ok(deck, tmp_path, src, [{"op": "pagenums", "rule": "auto"}])
    o1, o2, o3 = Presentation(str(out)).slides
    assert [shape_by_name(s, f"PN {k}").text_frame.text for k, s in
            enumerate((o1, o2, o3), 1)] == ["1", "2", "3"]
    assert shape_by_name(o2, "Year bottom").text_frame.text == "2024"
    assert shape_by_name(o2, "Year body").text_frame.text == "2024"
    assert shape_by_name(o3, "DigitTable").table.cell(0, 0).text == "7"
    grp_out = [sh for sh in o1.shapes if sh.shape_type == MSO_SHAPE_TYPE.GROUP][0]
    assert [c.text_frame.text for c in grp_out.shapes] == ["8"]


# --------------------------------------------------------------------------- A9 heavy

@pytest.mark.heavy
def test_A9_powerpoint_opens_without_repair(deck, tmp_path):
    import fitz
    a = make_png(tmp_path / "a.png", 400, 200)
    b = make_png(tmp_path / "b.png", 300, 300, (0, 0, 200))
    i = make_png(tmp_path / "i.png", 320, 240, (90, 0, 90))
    src = build_picture_deck(tmp_path / "TEST_MOCK_a9.pptx", a)
    other = import_source(tmp_path / "other.pptx", png=i)
    body = shape_by_name(Presentation(str(src)).slides[0], "Body 1").shape_id
    out = apply_ok(deck, tmp_path, src, [
        {"op": "duplicate", "slide": 2, "after": 3},
        {"op": "import", "from": str(other), "slides": "2", "at": 2},
        {"op": "image", "slide": 5, "shape": "Pic", "path": str(b)},  # the duplicate (last slide); a title ref would match 2
        {"op": "animate", "plan": {"slides": {1: {"transition": "fade",
                                                   "builds": [{"shapes": [body]}]}}}},
    ], name="TEST_MOCK_a9_out.pptx")
    n = len(Presentation(str(out)).slides)
    r = deck("render", out, "-o", tmp_path / "r", "--engine", "powerpoint")
    assert r.rc == 0, r
    pdf = tmp_path / "r" / (out.stem + ".pdf")
    with fitz.open(str(pdf)) as d:
        assert d.page_count == n


# --------------------------------------------------------------------------- A10 atomic

def test_A10_atomic_late_failure(deck, tmp_path):
    src = build_basic_deck(tmp_path / "in.pptx", n=3)
    apply_fails(deck, tmp_path, src, [
        {"op": "set_text", "slide": 1, "shape": "title", "text": "ok"},
        {"op": "delete", "slides": [2]},
        {"op": "set_text", "slide": 3, "shape": "title", "text": "fails: slide 3 gone"},
    ])


def test_A10_existing_output_preserved_on_failure(deck, tmp_path):
    src = build_basic_deck(tmp_path / "in.pptx", n=3)
    outdir = tmp_path / "outdir"
    outdir.mkdir()
    out = outdir / "out.pptx"
    out.write_bytes(b"TEST_MOCK previous output")
    r = deck("apply", src, write_spec(tmp_path / "s.yaml", [
        {"op": "set_text", "slide": 1, "shape": "title", "text": "ok"},
        {"op": "set_text", "slide": 1, "shape": "TEST_MOCK none", "text": "x"}]), "-o", out)
    assert r.rc != 0, r
    assert out.read_bytes() == b"TEST_MOCK previous output"
    assert [p.name for p in outdir.iterdir()] == ["out.pptx"]


# --------------------------------------------------------------------------- A12 new ops

def test_A12_table_cell(deck, tmp_path):
    prs = new_prs()
    for k in range(1, 3):
        add_basic_slide(prs, k)
    tbl = prs.slides[0].shapes.add_table(2, 3, Inches(0.5), Inches(5), Inches(6), Inches(1))
    tbl.name = "Tbl"
    for r in range(2):
        for c in range(3):
            cell = tbl.table.cell(r, c)
            cell.text = f"r{r}c{c}"
            cell.text_frame.paragraphs[0].runs[0].font.size = Pt(15)
    src = tmp_path / "in.pptx"
    prs.save(str(src))
    out = apply_ok(deck, tmp_path, src, [{"op": "table_cell", "slide": 1, "shape": "Tbl",
                                          "row": 2, "col": 3, "text": "NEWCELL"}])
    t = shape_by_name(Presentation(str(out)).slides[0], "Tbl").table
    assert t.cell(1, 2).text == "NEWCELL"
    assert t.cell(1, 2).text_frame.paragraphs[0].runs[0].font.size == Pt(15)
    assert t.cell(0, 0).text == "r0c0" and t.cell(1, 1).text == "r1c1"
    assert_slides_unchanged(src, out, [2])


def test_A12_table_cell_out_of_range(deck, tmp_path):
    prs = new_prs()
    add_basic_slide(prs, 1)
    prs.slides[0].shapes.add_table(2, 2, Inches(0.5), Inches(5), Inches(4), Inches(1)).name = "Tbl"
    src = tmp_path / "in.pptx"
    prs.save(str(src))
    apply_fails(deck, tmp_path, src, [{"op": "table_cell", "slide": 1, "shape": "Tbl",
                                       "row": 3, "col": 1, "text": "x"}])


def test_A12_add_slide(deck, tmp_path):
    src = build_basic_deck(tmp_path / "in.pptx", n=3)
    out = apply_ok(deck, tmp_path, src, [{"op": "add_slide", "layout": "Title Only", "after": 1,
                                          "title": "Added slide"}])
    prs = Presentation(str(out))
    assert len(prs.slides) == 4
    assert prs.slides[1].shapes.title.text == "Added slide"
    assert prs.slides[1].slide_layout.name == "Title Only"
    assert titles(out)[0] == "Slide 1 title1word" and titles(out)[2] == "Slide 2 title2word"


@pytest.mark.parametrize("to", ["front", "back"])
def test_A12_zorder(deck, tmp_path, to):
    src = build_basic_deck(tmp_path / "in.pptx", n=3)
    target = "title" if to == "front" else "Body 2"
    out = apply_ok(deck, tmp_path, src, [{"op": "zorder", "slide": 2, "shape": target, "to": to}])
    shapes = list(Presentation(str(out)).slides[1].shapes)
    if to == "front":
        assert shapes[-1].is_placeholder and shapes[-1].name.startswith("Title")
    else:
        assert shapes[0].name == "Body 2"
    assert_slides_unchanged(src, out, [1, 3])


def test_A12_rename(deck, tmp_path):
    src = build_basic_deck(tmp_path / "in.pptx", n=3)
    old = shape_by_name(Presentation(str(src)).slides[1], "Body 2")
    out = apply_ok(deck, tmp_path, src, [{"op": "rename", "slide": 2, "shape": "Body 2",
                                          "name": "Renamed body"}])
    new = shape_by_name(Presentation(str(out)).slides[1], "Renamed body")
    assert new.shape_id == old.shape_id
    assert_slides_unchanged(src, out, [1, 3])


def test_A12_alt_text(deck, tmp_path):
    png = make_png(tmp_path / "a.png", 400, 200)
    src = build_picture_deck(tmp_path / "in.pptx", png)
    pid = shape_by_name(Presentation(str(src)).slides[1], "Pic").shape_id
    out = apply_ok(deck, tmp_path, src, [{"op": "alt_text", "slide": 2, "shape": "Pic",
                                          "text": "A red block"}])
    assert cnvpr_attr(out, 2, pid, "descr") == "A red block"
    assert_slides_unchanged(src, out, [1, 3])


# --------------------------------------------------------------------------- A14 slide size

def test_A14_import_different_slide_size_refused(deck, tmp_path):
    src = build_basic_deck(tmp_path / "in.pptx", n=3, wide=True)
    other = import_source(tmp_path / "other43.pptx", wide=False)
    apply_fails(deck, tmp_path, src, [{"op": "import", "from": str(other), "slides": "2",
                                       "at": 2}])


# --------------------------------------------------------------------------- A15 image fit

def _replace(deck, tmp_path, src, png, name="out.pptx", **extra):
    return apply_ok(deck, tmp_path, src, [dict({"op": "image", "slide": 2, "shape": "Pic",
                                                "path": str(png)}, **extra)], name=name)


def _frame(path, n=2):
    p = shape_by_name(Presentation(str(path)).slides[n - 1], "Pic")
    return p, tuple(v / EMU_IN for v in (p.left, p.top, p.width, p.height))


def test_A15_contain_keeps_aspect_inside_frame(deck, tmp_path):
    a = make_png(tmp_path / "a.png", 400, 200)
    b = make_png(tmp_path / "b.png", 300, 300, (0, 0, 200))
    src = build_picture_deck(tmp_path / "in.pptx", a)
    _, (ox, oy, ow, oh) = _frame(src)
    for out in (_replace(deck, tmp_path, src, b, name="default.pptx"),
                _replace(deck, tmp_path, src, b, name="contain.pptx", fit="contain")):
        _, (x, y, w, h) = _frame(out)
        assert abs((w / h) - 1.0) <= 0.01
        assert x >= ox - 0.01 and y >= oy - 0.01
        assert x + w <= ox + ow + 0.01 and y + h <= oy + oh + 0.01
        assert abs((x + w / 2) - (ox + ow / 2)) < 0.01 and abs((y + h / 2) - (oy + oh / 2)) < 0.01
        assert abs(h - oh) / oh <= 0.01, "contain should fill the limiting dimension"


def test_A15_unreferenced_media_removed(deck, tmp_path):
    a = make_png(tmp_path / "a.png", 400, 200)
    b = make_png(tmp_path / "b.png", 300, 300, (0, 0, 200))
    src = build_picture_deck(tmp_path / "in.pptx", a)
    assert media_count(src, a.read_bytes()) == 1
    out = _replace(deck, tmp_path, src, b)
    assert media_count(out, a.read_bytes()) == 0
    assert media_count(out, b.read_bytes()) == 1


def test_A15_shared_media_kept(deck, tmp_path):
    a = make_png(tmp_path / "a.png", 400, 200)
    b = make_png(tmp_path / "b.png", 300, 300, (0, 0, 200))
    src = build_picture_deck(tmp_path / "in.pptx", a)
    prs = Presentation(str(src))
    prs.slides[2].shapes.add_picture(str(a), Inches(7), Inches(1.8), width=Inches(2)).name = "Pic"
    prs.save(str(src))
    out = _replace(deck, tmp_path, src, b)
    assert media_count(out, a.read_bytes()) == 1
    assert shape_by_name(Presentation(str(out)).slides[2], "Pic").image.blob == a.read_bytes()


def test_A15_alt_text_kept(deck, tmp_path):
    a = make_png(tmp_path / "a.png", 400, 200)
    b = make_png(tmp_path / "b.png", 300, 300, (0, 0, 200))
    src = build_picture_deck(tmp_path / "in.pptx", a)
    prs = Presentation(str(src))
    pic = shape_by_name(prs.slides[1], "Pic")
    pic._element.find("p:nvPicPr/p:cNvPr", NS).set("descr", "TEST_MOCK alt")
    prs.save(str(src))
    out = _replace(deck, tmp_path, src, b)
    assert cnvpr_attr(out, 2, pic.shape_id, "descr") == "TEST_MOCK alt"


def test_A15_fill_and_stretch_keep_frame(deck, tmp_path):
    a = make_png(tmp_path / "a.png", 400, 200)
    b = make_png(tmp_path / "b.png", 300, 300, (0, 0, 200))
    src = build_picture_deck(tmp_path / "in.pptx", a)
    _, frame = _frame(src)
    fill = _replace(deck, tmp_path, src, b, name="fill.pptx", fit="fill")
    p, f = _frame(fill)
    assert all(abs(u - v) < 0.005 for u, v in zip(f, frame))
    assert p.crop_top > 0 and p.crop_bottom > 0
    assert abs(p.crop_left) < 1e-6 and abs(p.crop_right) < 1e-6
    stretch = _replace(deck, tmp_path, src, b, name="stretch.pptx", fit="stretch")
    p, f = _frame(stretch)
    assert all(abs(u - v) < 0.005 for u, v in zip(f, frame))
    assert all(abs(c) < 1e-6 for c in (p.crop_top, p.crop_bottom, p.crop_left, p.crop_right))


def test_A15_svg_refused(deck, tmp_path):
    a = make_png(tmp_path / "a.png", 400, 200)
    src = build_picture_deck(tmp_path / "in.pptx", a)
    svg = tmp_path / "x.svg"
    svg.write_text('<svg xmlns="http://www.w3.org/2000/svg" width="10" height="10"/>')
    apply_fails(deck, tmp_path, src, [{"op": "image", "slide": 2, "shape": "Pic",
                                       "path": str(svg)}])
