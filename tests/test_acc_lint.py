"""Acceptance: lint (L1-L7)."""
import pytest
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt

from conftest import (LAYOUT_BLANK, LAYOUT_TITLE_CONTENT, LAYOUT_TITLE_ONLY, add_pagenum_box,
                      add_textbox, find_json, make_png, new_prs, set_title, soffice_pdf,
                      write_yaml)

KEYS = {"slide", "shape_id", "rule", "severity", "msg"}


def findings_of(result):
    data = find_json(result.out)
    if isinstance(data, dict):
        data = data["findings"]
    assert isinstance(data, list)
    return data


def lint(deck, src, *extra):
    r = deck("lint", src, "--json", *extra)
    assert r.rc in (0, 1), r
    return r, findings_of(r)


# --------------------------------------------------------------------------- fixtures

def clean_slide(prs, k=1, png=None):
    """Title + body (18pt, 3 bullets) + picture, no overlap."""
    s = prs.slides.add_slide(prs.slide_layouts[LAYOUT_TITLE_ONLY])
    set_title(s, f"Clean slide {k}", size=32)
    add_textbox(s, 0.5, 1.8, 4.5, 3.0, ["First point", "Second point", "Third point"],
                name="Body")
    if png:
        s.shapes.add_picture(str(png), Inches(5.5), Inches(1.8), width=Inches(4.0)).name = "Pic"
    return s


def build(tmp_path, name, fill, n=1):
    """Deck of n slides; fill(prs, png) adds whatever it needs. Returns path."""
    png = make_png(tmp_path / f"{name}.png", 400, 300)
    prs = new_prs()
    fill(prs, png)
    path = tmp_path / f"{name}.pptx"
    prs.save(str(path))
    return path


def v_off_slide(prs, png):
    s = clean_slide(prs, png=None)
    return s, add_textbox(s, 8.0, 5.0, 3.0, 1.0, ["Off the edge"], name="Off")


def v_overlap(prs, png):
    s = prs.slides.add_slide(prs.slide_layouts[LAYOUT_TITLE_ONLY])
    set_title(s, "Overlap", size=32)
    add_textbox(s, 1.0, 2.0, 4.0, 2.0, ["Box A text"], name="A")
    return s, add_textbox(s, 2.0, 2.5, 4.0, 2.0, ["Box B text"], name="B")


def v_small_font(prs, png):
    s = prs.slides.add_slide(prs.slide_layouts[LAYOUT_TITLE_ONLY])
    set_title(s, "Small font", size=32)
    return s, add_textbox(s, 0.5, 1.8, 6.0, 2.0, ["Tiny text here"], size=8, name="Tiny")


def v_overflow_est(prs, png):
    s = prs.slides.add_slide(prs.slide_layouts[LAYOUT_TITLE_ONLY])
    set_title(s, "Overflow", size=32)
    long = "word " * 80
    return s, add_textbox(s, 0.5, 1.8, 2.0, 0.5, [long], size=18, name="Long", autofit_off=True)


def v_empty_placeholder(prs, png):
    s = prs.slides.add_slide(prs.slide_layouts[LAYOUT_TITLE_CONTENT])
    set_title(s, "Empty body", size=32)
    body = [sh for sh in s.placeholders if sh.placeholder_format.idx == 1][0]
    return s, body


def v_no_title(prs, png):
    s = prs.slides.add_slide(prs.slide_layouts[LAYOUT_BLANK])
    add_textbox(s, 0.5, 1.8, 6.0, 2.0, ["Body without a title"], name="Body")
    return s, None


def v_pagenum_seq(prs, png):
    for k, t in enumerate(["1", "3", "2"], 1):
        s = clean_slide(prs, k)
        add_pagenum_box(s, t)
    return None, None


def v_font_mix(prs, png):
    s = prs.slides.add_slide(prs.slide_layouts[LAYOUT_TITLE_ONLY])
    set_title(s, "Fonts", size=32)
    for i, f in enumerate(["Arial", "Georgia", "Verdana", "Courier New"]):
        add_textbox(s, 0.5 + 2.3 * i, 2.0, 2.0, 1.0, [f"in {f}"], font=f, name=f"F{i}")
    return s, None


VIOLATIONS = {
    "off-slide": v_off_slide,
    "overlap": v_overlap,
    "small-font": v_small_font,
    "overflow-est": v_overflow_est,
    "empty-placeholder": v_empty_placeholder,
    "no-title": v_no_title,
    "pagenum-seq": v_pagenum_seq,
    "font-mix": v_font_mix,
}


def build_violation(tmp_path, rule):
    holder = {}

    def fill(prs, png):
        holder["shape"] = VIOLATIONS[rule](prs, png)[1]
    path = build(tmp_path, rule, fill)
    sh = holder["shape"]
    return path, (sh.shape_id if sh is not None else None)


def build_clean(tmp_path, n=1):
    return build(tmp_path, "clean", lambda prs, png: [clean_slide(prs, k, png)
                                                      for k in range(1, n + 1)])


# --------------------------------------------------------------------------- L1

def test_L1_clean_fixture_silent(deck, tmp_path):
    r, f = lint(deck, build_clean(tmp_path, n=2))
    assert f == [] and r.rc == 0, f


@pytest.mark.parametrize("rule", list(VIOLATIONS))
def test_L1_rule_fires(deck, tmp_path, rule):
    src, shape_id = build_violation(tmp_path, rule)
    _, f = lint(deck, src)
    hits = [x for x in f if x["rule"] == rule]
    assert hits, f"{rule} did not fire: {f}"
    if shape_id is not None:
        assert any(x["shape_id"] == shape_id for x in hits), hits


def test_L1_min_font_flag(deck, tmp_path):
    src = build_clean(tmp_path)
    _, f = lint(deck, src, "--min-font", "20")
    assert any(x["rule"] == "small-font" for x in f)


@pytest.mark.parametrize("texts", [["3", "4", "5"], ["1", "2", None, "4"]],
                         ids=["start_3", "skipped_section"])
def test_L1_pagenum_seq_accepts_consistent(deck, tmp_path, texts):
    def fill(prs, png):
        for k, t in enumerate(texts, 1):
            s = clean_slide(prs, k)
            if t is not None:
                add_pagenum_box(s, t)
    _, f = lint(deck, build(tmp_path, "pn", fill))
    assert not [x for x in f if x["rule"] == "pagenum-seq"], f


def test_L1_font_mix_ignores_symbol_fonts(deck, tmp_path):
    def fill(prs, png):
        s = prs.slides.add_slide(prs.slide_layouts[LAYOUT_TITLE_ONLY])
        set_title(s, "Fonts", size=32)
        for i, font in enumerate(["Arial", "Georgia", "Symbol", "Wingdings", "Webdings"]):
            add_textbox(s, 0.3 + 1.9 * i, 2.0, 1.7, 1.0, [f"x{i}"], font=font, name=f"F{i}")
    _, f = lint(deck, build(tmp_path, "sym", fill))
    assert not [x for x in f if x["rule"] == "font-mix"], f


# --------------------------------------------------------------------------- L2

def l2_background(prs, png):
    s = prs.slides.add_slide(prs.slide_layouts[LAYOUT_TITLE_ONLY])
    bg = s.shapes.add_picture(str(png), 0, 0, prs.slide_width, prs.slide_height)
    s.shapes._spTree.remove(bg._element)
    s.shapes._spTree.insert(2, bg._element)
    set_title(s, "Over background", size=32)
    add_textbox(s, 0.5, 1.8, 6.0, 2.0, ["Body over background"])


def l2_background_rect(prs, png):
    s = prs.slides.add_slide(prs.slide_layouts[LAYOUT_TITLE_ONLY])
    bg = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
    s.shapes._spTree.remove(bg._element)
    s.shapes._spTree.insert(2, bg._element)
    set_title(s, "Over background rect", size=32)
    add_textbox(s, 0.5, 1.8, 6.0, 2.0, ["Body over background"])


def l2_group(prs, png):
    s = prs.slides.add_slide(prs.slide_layouts[LAYOUT_TITLE_ONLY])
    set_title(s, "Group", size=32)
    g = s.shapes.add_group_shape()
    for i in range(2):
        tb = g.shapes.add_textbox(Inches(1 + i), Inches(2 + 0.3 * i), Inches(3), Inches(1))
        tb.text_frame.text = f"child {i}"
        tb.text_frame.paragraphs[0].runs[0].font.size = Pt(18)


def l2_label_in_box(prs, png):
    s = prs.slides.add_slide(prs.slide_layouts[LAYOUT_TITLE_ONLY])
    set_title(s, "Label", size=32)
    s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(2), Inches(2), Inches(4), Inches(2)).name = "Box"
    add_textbox(s, 3.0, 2.75, 2.0, 0.5, ["Label"], name="Label")


def l2_rotated(prs, png):
    s = prs.slides.add_slide(prs.slide_layouts[LAYOUT_TITLE_ONLY])
    set_title(s, "Rotated", size=32)
    add_textbox(s, 1.0, 2.0, 4.0, 2.0, ["Box A text"], name="A")
    b = add_textbox(s, 2.0, 2.5, 4.0, 2.0, ["Rotated B"], name="B")
    b.rotation = 30
    c = add_textbox(s, 8.5, 5.0, 2.0, 0.5, ["Rotated edge"], name="C")
    c.rotation = 90


@pytest.mark.parametrize("fill", [l2_background, l2_background_rect, l2_group, l2_label_in_box,
                                  l2_rotated],
                         ids=["bg_picture", "bg_rect", "group_children", "label_in_box",
                              "rotated"])
def test_L2_overlap_exemptions(deck, tmp_path, fill):
    _, f = lint(deck, build(tmp_path, "l2", fill))
    bad = {"overlap"} | ({"off-slide"} if fill is l2_rotated else set())
    assert not [x for x in f if x["rule"] in bad], f


# --------------------------------------------------------------------------- L3

def overflow_pdf_fixture(prs, png):
    s = prs.slides.add_slide(prs.slide_layouts[LAYOUT_TITLE_ONLY])
    set_title(s, "Forced overflow", size=32)
    add_textbox(s, 1.0, 2.0, 3.0, 0.5, ["overflowing words " * 30], size=18, name="Spill",
                autofit_off=True)


@pytest.mark.soffice
def test_L3_overflow_pdf_fires(deck, tmp_path):
    src = build(tmp_path, "spill", overflow_pdf_fixture)
    pdf = soffice_pdf(src, tmp_path / "pdf")
    r, f = lint(deck, src, "--pdf", pdf)
    hits = [x for x in f if x["rule"] == "overflow-pdf"]
    assert hits and all(x["severity"] == "error" and x["slide"] == 1 for x in hits), f
    assert r.rc == 1


@pytest.mark.soffice
def test_L3_overflow_pdf_silent_on_clean(deck, tmp_path):
    src = build_clean(tmp_path, n=2)
    pdf = soffice_pdf(src, tmp_path / "pdf")
    _, f = lint(deck, src, "--pdf", pdf)
    assert not [x for x in f if x["rule"] == "overflow-pdf"], f


# --------------------------------------------------------------------------- L4

@pytest.mark.parametrize("rule", list(VIOLATIONS) + ["clean"])
def test_L4_json_schema_and_exit(deck, tmp_path, rule):
    src = build_clean(tmp_path) if rule == "clean" else build_violation(tmp_path, rule)[0]
    r, f = lint(deck, src)
    for x in f:
        assert KEYS <= set(x), x
        assert x["severity"] in ("error", "warn")
        assert isinstance(x["slide"], int) and x["slide"] >= 1
        assert x["shape_id"] is None or isinstance(x["shape_id"], int)
        assert isinstance(x["msg"], str) and x["msg"]
    assert r.rc == (1 if any(x["severity"] == "error" for x in f) else 0)


def test_L4_warn_only_exits_zero(deck, tmp_path):
    src, _ = build_violation(tmp_path, "small-font")
    r, f = lint(deck, src)
    sf = [x for x in f if x["rule"] == "small-font"]
    assert sf and all(x["severity"] == "warn" for x in sf)
    if all(x["severity"] == "warn" for x in f):
        assert r.rc == 0


# --------------------------------------------------------------------------- L5

def test_L5_png_dir_prints_only_flagged(deck, tmp_path):
    def fill(prs, png):
        clean_slide(prs, 1)
        v_off_slide(prs, png)
        clean_slide(prs, 3)
    src = build(tmp_path, "deck", fill)
    pngdir = tmp_path / "png"
    pngdir.mkdir()
    for k in (1, 2, 3):
        make_png(pngdir / f"deck-{k:02d}.png", 40, 30)
    r = deck("lint", src, "--png-dir", pngdir)
    assert r.rc in (0, 1), r
    printed = [l.strip() for l in r.out.splitlines() if l.strip().endswith(".png")]
    assert [p.replace("\\", "/").rsplit("/", 1)[-1] for p in printed] == ["deck-02.png"], r.out


# --------------------------------------------------------------------------- L6

def _key(x):
    return (x["slide"], x["shape_id"], x["rule"])


def two_small_font_slides(prs, png):
    for k in (1, 2):
        s = prs.slides.add_slide(prs.slide_layouts[LAYOUT_TITLE_ONLY])
        set_title(s, f"Small {k}", size=32)
        add_textbox(s, 0.5, 1.8, 4.0, 1.0, ["tiny one"], size=8, name="T1")
        add_textbox(s, 0.5, 3.5, 4.0, 1.0, ["tiny two"], size=8, name="T2")
        add_textbox(s, 8.0, 5.0, 3.0, 1.0, ["off edge"], name="Off")


@pytest.mark.parametrize("by", ["slide", "shape"])
def test_L6_suppress_exact(deck, tmp_path, by):
    src = build(tmp_path, "sup", two_small_font_slides)
    _, base = lint(deck, src)
    t1 = sorted(x["shape_id"] for x in base if x["rule"] == "small-font" and x["slide"] == 1)
    assert len(t1) == 2, base
    if by == "slide":
        entry = {"slide": 2, "rule": "small-font"}
        match = lambda x: x["slide"] == 2 and x["rule"] == "small-font"
    else:
        entry = {"slide": 1, "shape": t1[0], "rule": "small-font"}
        match = lambda x: (x["slide"], x["shape_id"], x["rule"]) == (1, t1[0], "small-font")
    cfg = write_yaml(tmp_path / "lint.yaml", {"suppress": [entry]})
    _, got = lint(deck, src, "--config", cfg)
    assert sorted(map(_key, got)) == sorted(_key(x) for x in base if not match(x))


def test_L6_config_min_font(deck, tmp_path):
    src = build_clean(tmp_path)
    cfg = write_yaml(tmp_path / "lint.yaml", {"min_font": 20})
    _, f = lint(deck, src, "--config", cfg)
    assert any(x["rule"] == "small-font" for x in f)


# --------------------------------------------------------------------------- L7

def test_L7_cjk_fitting_box_not_flagged(deck, tmp_path):
    def fill(prs, png):
        s = prs.slides.add_slide(prs.slide_layouts[LAYOUT_TITLE_ONLY])
        set_title(s, "CJK", size=32)
        add_textbox(s, 0.5, 1.8, 4.0, 0.8, ["电池组容量计算"], size=18, name="CJK",
                    autofit_off=True)
    _, f = lint(deck, build(tmp_path, "cjk", fill))
    assert not [x for x in f if x["rule"] == "overflow-est"], f


def test_L7_cjk_uses_full_width_estimate(deck, tmp_path):
    # 12 CJK chars at 18pt: 1.5 in at 0.5 em (fits 2.0 in box), 3.0 in at 1.0 em (wraps to 2 lines,
    # which do not fit a 0.45 in tall box)
    def fill(prs, png):
        s = prs.slides.add_slide(prs.slide_layouts[LAYOUT_TITLE_ONLY])
        set_title(s, "CJK", size=32)
        add_textbox(s, 0.5, 1.8, 2.0, 0.45, ["电池组容量计算方法说明书"], size=18, name="CJK",
                    autofit_off=True)
    _, f = lint(deck, build(tmp_path, "cjk2", fill))
    assert [x for x in f if x["rule"] == "overflow-est"], f
