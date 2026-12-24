"""Hardening H21 (lint rules stretched-image, no-alt-text, empty-placeholder, low-contrast) and
H22 (overflow-est with real glyph widths when the font file is on the system)."""
import math
from pathlib import Path

import pytest
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Inches

from conftest import (LAYOUT_TITLE_CONTENT, LAYOUT_TITLE_ONLY, add_textbox, find_json, make_png,
                      new_prs, set_title, soffice_pdf)
from test_harden2_common import cli  # noqa: F401


def lint(cli, src, *extra):
    r = cli("lint", src, "--json", *extra)
    assert r.rc in (0, 1), r
    data = find_json(r.out)
    if isinstance(data, dict):
        data = data["findings"]
    assert isinstance(data, list), r
    return r, data


def of_rule(findings, rule):
    return [f for f in findings if f["rule"] == rule]


def save(prs, path):
    prs.save(str(path))
    return Path(path)


def base_slide(prs, title="TEST_MOCK slide"):
    """Title Only slide, 32 pt title, 18 pt body text box (clean)."""
    s = prs.slides.add_slide(prs.slide_layouts[LAYOUT_TITLE_ONLY])
    set_title(s, title, size=32)
    add_textbox(s, 0.5, 1.8, 4.0, 2.0, ["First point", "Second point"], name="Body")
    return s


def add_pic(slide, png, x, y, w, h, descr="TEST_MOCK alt text", name="Pic"):
    pic = slide.shapes.add_picture(str(png), Inches(x), Inches(y), Inches(w), Inches(h))
    pic.name = name
    cnvpr = pic._element.nvPicPr.cNvPr
    if descr is None:
        cnvpr.attrib.pop("descr", None)
    else:
        cnvpr.set("descr", descr)
    return pic


def add_chart(slide, descr="TEST_MOCK chart alt"):
    cd = CategoryChartData()
    cd.categories = ["a", "b"]
    cd.add_series("s", (1, 2))
    gf = slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(5.0), Inches(4.2),
                                Inches(3.0), Inches(2.5), cd)
    gf.name = "Chart"
    if descr is not None:
        gf._element.nvGraphicFramePr.cNvPr.set("descr", descr)
    return gf


def clean_deck(tmp_path):
    """Title + body + 4:3 picture drawn at 4:3 with alt text + chart with alt text, black text
    on white: none of the H21 rules may fire."""
    png = make_png(tmp_path / "img.png", 400, 300)
    prs = new_prs()
    s = base_slide(prs)
    add_pic(s, png, 5.0, 1.8, 3.2, 2.4)
    add_chart(s)
    return save(prs, tmp_path / "clean.pptx")


def test_H21_clean_fixture_silent(cli, tmp_path):
    """H21: the clean fixture gets no finding from any rule (new ones included), exit 0."""
    r, f = lint(cli, clean_deck(tmp_path))
    assert f == [] and r.rc == 0, f


# --------------------------------------------------------------------------- stretched-image

@pytest.mark.parametrize("w,h", [(4.0, 1.5), (2.0, 3.0), (3.2, 2.4 * 1.06)],
                         ids=["wide", "tall", "6pct"])
def test_H21_stretched_image_fires(cli, tmp_path, w, h):
    """H21: picture frame aspect differs from the image's pixel aspect (4:3) by > 5%, no crop."""
    png = make_png(tmp_path / "img.png", 400, 300)
    prs = new_prs()
    pic = add_pic(base_slide(prs), png, 5.0, 1.8, w, h)
    _, f = lint(cli, save(prs, tmp_path / "in.pptx"))
    hits = of_rule(f, "stretched-image")
    assert [(x["slide"], x["shape_id"]) for x in hits] == [(1, pic.shape_id)], f


@pytest.mark.parametrize("w,h", [(3.2, 2.4), (3.2, 2.4 * 1.01), (3.2, 2.4 * 1.03), (1.6, 1.2)],
                         ids=["exact", "1pct", "3pct", "scaled"])
def test_H21_stretched_image_silent_within_5pct(cli, tmp_path, w, h):
    """H21: aspect within 5% (any scale) -> no stretched-image."""
    png = make_png(tmp_path / "img.png", 400, 300)
    prs = new_prs()
    add_pic(base_slide(prs), png, 5.0, 1.8, w, h)
    _, f = lint(cli, save(prs, tmp_path / "in.pptx"))
    assert of_rule(f, "stretched-image") == [], f


def test_H21_stretched_image_silent_when_cropped(cli, tmp_path):
    """H21: a 4:3 image in a 8:3 frame cropped (srcRect t/b 25%) to that aspect -> silent."""
    png = make_png(tmp_path / "img.png", 400, 300)
    prs = new_prs()
    pic = add_pic(base_slide(prs), png, 5.0, 1.8, 4.0, 1.5)
    pic.crop_top = 0.25
    pic.crop_bottom = 0.25
    _, f = lint(cli, save(prs, tmp_path / "in.pptx"))
    assert of_rule(f, "stretched-image") == [], f


# --------------------------------------------------------------------------- no-alt-text

@pytest.mark.parametrize("descr", [None, ""], ids=["absent", "empty"])
def test_H21_no_alt_text_fires_info(cli, tmp_path, descr):
    """H21: picture and chart without descr -> no-alt-text, severity info, lint exit 0."""
    png = make_png(tmp_path / "img.png", 400, 300)
    prs = new_prs()
    s = base_slide(prs)
    pic = add_pic(s, png, 5.0, 1.8, 3.2, 2.4, descr=descr)
    chart = add_chart(s, descr=descr)
    r, f = lint(cli, save(prs, tmp_path / "in.pptx"))
    hits = of_rule(f, "no-alt-text")
    assert sorted(x["shape_id"] for x in hits) == sorted([pic.shape_id, chart.shape_id]), f
    assert {x["severity"] for x in hits} == {"info"}, hits
    assert {x["slide"] for x in hits} == {1}
    assert r.rc == 0, r


def test_H21_no_alt_text_does_not_flag_slide(cli, tmp_path):
    """H21: info findings do not flag a slide in --png-dir mode."""
    png = make_png(tmp_path / "img.png", 400, 300)
    prs = new_prs()
    add_pic(base_slide(prs, "TEST_MOCK one"), png, 5.0, 1.8, 3.2, 2.4, descr=None)
    base_slide(prs, "TEST_MOCK two")
    src = save(prs, tmp_path / "deck.pptx")
    pngdir = tmp_path / "png"
    pngdir.mkdir()
    for k in (1, 2):
        make_png(pngdir / f"deck-{k:02d}.png", 40, 30)
    r = cli("lint", src, "--json", "--png-dir", pngdir)
    assert r.rc == 0, r
    data = find_json(r.out)
    assert of_rule(data["findings"], "no-alt-text"), data
    assert data["flagged_pngs"] == [], data


# --------------------------------------------------------------------------- empty-placeholder

def test_H21_empty_placeholder_fires_on_content_and_subtitle(cli, tmp_path):
    """H21: content placeholder and subtitle placeholder left empty (would show prompt text)."""
    prs = new_prs()
    s1 = prs.slides.add_slide(prs.slide_layouts[LAYOUT_TITLE_CONTENT])
    set_title(s1, "TEST_MOCK body empty", size=32)
    body = [p for p in s1.placeholders if p.placeholder_format.idx == 1][0]
    s2 = prs.slides.add_slide(prs.slide_layouts[0])
    set_title(s2, "TEST_MOCK subtitle empty", size=32)
    sub = [p for p in s2.placeholders if p.placeholder_format.idx == 1][0]
    _, f = lint(cli, save(prs, tmp_path / "in.pptx"))
    got = {(x["slide"], x["shape_id"]) for x in of_rule(f, "empty-placeholder")}
    assert got == {(1, body.shape_id), (2, sub.shape_id)}, f


def test_H21_empty_placeholder_silent_when_filled(cli, tmp_path):
    """H21: the same placeholders with text -> silent."""
    prs = new_prs()
    s1 = prs.slides.add_slide(prs.slide_layouts[LAYOUT_TITLE_CONTENT])
    set_title(s1, "TEST_MOCK body filled", size=32)
    [p for p in s1.placeholders if p.placeholder_format.idx == 1][0].text_frame.text = "Filled"
    s2 = prs.slides.add_slide(prs.slide_layouts[0])
    set_title(s2, "TEST_MOCK subtitle filled", size=32)
    [p for p in s2.placeholders if p.placeholder_format.idx == 1][0].text_frame.text = "Sub"
    _, f = lint(cli, save(prs, tmp_path / "in.pptx"))
    assert of_rule(f, "empty-placeholder") == [], f


# --------------------------------------------------------------------------- low-contrast

def _lum(hexrgb):
    def ch(v):
        c = v / 255
        return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4
    r, g, b = (int(hexrgb[i:i + 2], 16) for i in (0, 2, 4))
    return 0.2126 * ch(r) + 0.7152 * ch(g) + 0.0722 * ch(b)


def contrast(a, b):
    la, lb = sorted((_lum(a), _lum(b)), reverse=True)
    return (la + 0.05) / (lb + 0.05)


def grey_with_ratio(lo, hi, bg="FFFFFF"):
    """First grey #vvvvvv whose WCAG contrast against bg lies in [lo, hi]."""
    for v in range(256):
        c = f"{v:02X}" * 3
        if lo <= contrast(c, bg) <= hi:
            return c
    raise AssertionError("fixture: no grey in range")


def contrast_deck(tmp_path, text_hex, fill_hex=None, slide_bg_hex=None, name="in.pptx"):
    prs = new_prs()
    s = base_slide(prs)
    if slide_bg_hex:
        s.background.fill.solid()
        s.background.fill.fore_color.rgb = RGBColor.from_string(slide_bg_hex)
    tb = add_textbox(s, 5.0, 1.8, 4.0, 1.0, ["TEST_MOCK label"], name="Label")
    if fill_hex:
        tb.fill.solid()
        tb.fill.fore_color.rgb = RGBColor.from_string(fill_hex)
    tb.text_frame.paragraphs[0].runs[0].font.color.rgb = RGBColor.from_string(text_hex)
    return save(prs, tmp_path / name), tb.shape_id


@pytest.mark.parametrize("fill,bg", [("FFFFFF", None), (None, "FFFFFF"), ("1F3864", None)],
                         ids=["shape_fill", "slide_background", "dark_fill"])
def test_H21_low_contrast_fires(cli, tmp_path, fill, bg):
    """H21: explicit text colour vs explicit solid fill/background, ratio < 3:1 -> fires."""
    against = fill or bg
    text = "EEEEEE" if against == "FFFFFF" else "2F4F6F"
    assert contrast(text, against) < 3, "fixture"
    src, sid = contrast_deck(tmp_path, text, fill_hex=fill, slide_bg_hex=bg)
    _, f = lint(cli, src)
    assert [(x["slide"], x["shape_id"]) for x in of_rule(f, "low-contrast")] == [(1, sid)], f


def test_H21_low_contrast_threshold(cli, tmp_path):
    """H21: just under 3:1 fires, just over 3:1 is silent (WCAG contrast ratio)."""
    under = grey_with_ratio(2.7, 2.95)
    over = grey_with_ratio(3.05, 3.3)
    src, sid = contrast_deck(tmp_path, under, fill_hex="FFFFFF")
    _, f = lint(cli, src)
    assert [x["shape_id"] for x in of_rule(f, "low-contrast")] == [sid], (under, f)
    src2, _ = contrast_deck(tmp_path, over, fill_hex="FFFFFF", name="over.pptx")
    _, f2 = lint(cli, src2)
    assert of_rule(f2, "low-contrast") == [], (over, f2)


@pytest.mark.parametrize("text,fill", [("000000", "FFFFFF"), ("EEEEEE", None)],
                         ids=["black_on_white", "no_explicit_fill"])
def test_H21_low_contrast_silent(cli, tmp_path, text, fill):
    """H21: good contrast, or no explicit fill/background colour -> silent."""
    src, _ = contrast_deck(tmp_path, text, fill_hex=fill)
    _, f = lint(cli, src)
    assert of_rule(f, "low-contrast") == [], f


# --------------------------------------------------------------------------- H22 overflow-est

FONT_DIRS = [Path("/System/Library/Fonts/Supplemental"), Path("/System/Library/Fonts"),
             Path("/Library/Fonts"), Path.home() / "Library/Fonts"]
NARROW = [("Arial Narrow", "Arial Narrow.ttf"), ("Arial", "Arial.ttf")]
WIDE = [("Verdana", "Verdana.ttf"), ("Arial", "Arial.ttf")]
SIZE_PT = 18
EM_IN = SIZE_PT / 72
INSET_W, INSET_H = 0.2, 0.1      # default lIns+rIns, tIns+bIns (inches)
PITCH_IN = 1.1 * EM_IN           # DESIGN: line pitch 1.1 em
BOX_W = 4.2


def _font_file(fname):
    for d in FONT_DIRS:
        p = d / fname
        if p.is_file():
            return p
    return None


def _wrap_lines(words, width_of, usable):
    """Greedy word wrap; width_of(str) in inches."""
    lines, cur = 1, ""
    for w in words:
        cand = w if not cur else cur + " " + w
        if width_of(cand) <= usable or not cur:
            cur = cand
        else:
            lines, cur = lines + 1, w
    return lines


def _need(lines):
    return lines * PITCH_IN + INSET_H


def _limit(box_h):
    return box_h + max(0.15, 0.15 * box_h)  # DESIGN: fires above box + max(0.15 in, 15%)


def _measure(path):
    from PIL import ImageFont
    font = ImageFont.truetype(str(path), 1000)
    return lambda s: font.getlength(s) / 1000 * EM_IN


def _estimate(s):
    return len(s) * 0.5 * EM_IN  # DESIGN: 0.5 em per (latin lowercase) char


def _pick(cands, words, make_premise):
    for family, fname in cands:
        path = _font_file(fname)
        if path is None:
            continue
        real = _wrap_lines(words, _measure(path), BOX_W - INSET_W)
        est_greedy = _wrap_lines(words, _estimate, BOX_W - INSET_W)
        est_total = math.ceil(_estimate(" ".join(words)) / (BOX_W - INSET_W))
        box_h = make_premise(real, est_greedy, est_total)
        if box_h is not None:
            return family, box_h
    pytest.skip(f"no usable font file found for {[c[0] for c in cands]}")


def _overflow_deck(tmp_path, family, words, box_h):
    prs = new_prs()
    s = base_slide(prs)
    tb = add_textbox(s, 5.0, 1.8, BOX_W, box_h, [" ".join(words)], size=SIZE_PT, font=family,
                     name="Measured", autofit_off=True)
    return save(prs, tmp_path / f"{family.replace(' ', '_')}.pptx"), tb.shape_id


NARROW_WORDS = ["fill", "lilt", "tilt", "ill"] * 15
WIDE_WORDS = ["mmm", "www", "mwm", "mmw"] * 10


def _narrow_premise(real, est_greedy, est_total):
    box_h = _need(real) + 0.1
    est = min(est_greedy, est_total)
    return box_h if _need(est) > _limit(box_h) + 0.3 else None


def _wide_premise(real, est_greedy, est_total):
    box_h = _need(max(est_greedy, est_total)) + 0.05
    return box_h if _need(real) > _limit(box_h) + 0.3 else None


def test_H22_narrow_font_fits_with_real_widths(cli, tmp_path):
    """H22: text in a narrow font that fits by real glyph widths (but not by the 0.5 em
    estimate) is not flagged by overflow-est."""
    family, box_h = _pick(NARROW, NARROW_WORDS, _narrow_premise)
    src, sid = _overflow_deck(tmp_path, family, NARROW_WORDS, box_h)
    _, f = lint(cli, src)
    assert [x for x in of_rule(f, "overflow-est") if x["shape_id"] == sid] == [], (family, f)


def test_H22_wide_font_overflows_with_real_widths(cli, tmp_path):
    """H22: text in a wide font that fits by the 0.5 em estimate but overflows by real glyph
    widths is flagged by overflow-est."""
    family, box_h = _pick(WIDE, WIDE_WORDS, _wide_premise)
    src, sid = _overflow_deck(tmp_path, family, WIDE_WORDS, box_h)
    _, f = lint(cli, src)
    assert [(x["slide"], x["shape_id"]) for x in of_rule(f, "overflow-est")] == [(1, sid)], \
        (family, f)


def test_H22_unknown_font_falls_back_to_estimate(cli, tmp_path):
    """H22: same narrow-glyph text in a font that is not on the system -> today's estimate
    (flagged)."""
    _, box_h = _pick(NARROW, NARROW_WORDS, _narrow_premise)
    src, sid = _overflow_deck(tmp_path, "TEST_MOCK Missing Font", NARROW_WORDS, box_h)
    _, f = lint(cli, src)
    assert [x["shape_id"] for x in of_rule(f, "overflow-est")] == [sid], f


@pytest.mark.soffice
@pytest.mark.parametrize("which", ["narrow", "wide"])
def test_H22_fixture_premise_matches_render(cli, tmp_path, which):
    """H22 (fixture guard): soffice agrees with the real-width premise: the narrow box shows no
    overflow-pdf, the wide box does. If this fails, the H22 fixtures are wrong, not lint."""
    cands, words, premise = ((NARROW, NARROW_WORDS, _narrow_premise) if which == "narrow"
                             else (WIDE, WIDE_WORDS, _wide_premise))
    family, box_h = _pick(cands, words, premise)
    src, sid = _overflow_deck(tmp_path, family, words, box_h)
    pdf = soffice_pdf(src, tmp_path / "pdf")
    _, f = lint(cli, src, "--pdf", pdf)
    hits = [x for x in of_rule(f, "overflow-pdf") if x["shape_id"] == sid]
    assert bool(hits) == (which == "wide"), (family, f)
