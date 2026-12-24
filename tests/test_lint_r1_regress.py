"""Regression tests for critic round 1 on the slice C lint rules (stretched-image, low-contrast,
no-title, H22 font faces, off-slide bleed). Fixtures are built in tmp_path and adapted from the
critic's counter-fixtures; each docstring cites the finding."""
from pathlib import Path

import pytest
from PIL import Image
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt

from conftest import LAYOUT_BLANK, LAYOUT_TITLE_ONLY, add_textbox, find_json, new_prs, set_title
from test_harden2_common import cli  # noqa: F401

A = "http://schemas.openxmlformats.org/drawingml/2006/main"


def lint(cli, prs, tmp_path, name="d.pptx"):
    path = Path(tmp_path) / name
    prs.save(str(path))
    r = cli("lint", path, "--json")
    assert r.rc in (0, 1), r
    data = find_json(r.out)
    if isinstance(data, dict):
        data = data["findings"]
    return data


def of(findings, rule, slide=None):
    return [f for f in findings if f["rule"] == rule and slide in (None, f["slide"])]


def wide():
    return new_prs(wide=True)


def png(tmp_path, name, w, h, half=None):
    """Red PNG; half='left'/'right' makes that half fully transparent (RGBA)."""
    im = Image.new("RGBA", (w, h), (200, 30, 30, 255))
    if half:
        xs = range(0, w // 2) if half == "left" else range(w // 2, w)
        for x in xs:
            for y in range(h):
                im.putpixel((x, y), (0, 0, 0, 0))
    p = Path(tmp_path) / name
    im.save(p, format="PNG")
    return p


def titled(prs, title, layout=LAYOUT_TITLE_ONLY):
    s = prs.slides.add_slide(prs.slide_layouts[layout])
    if title:
        set_title(s, title, size=32)
    return s


# --------------------------------------------------------------------------- 1 stretched-image

def test_R1_1_rot90_matching_frame_not_stretched(cli, tmp_path):
    """Critic finding 1: rotation never changes the aspect. A 4:3 image in a 4x3 in frame
    rotated 90 deg is drawn undistorted (soffice render: round circle) and must stay silent."""
    prs = wide()
    s = titled(prs, "rot90")
    pic = s.shapes.add_picture(str(png(tmp_path, "a.png", 400, 300)), Inches(4), Inches(2),
                               Inches(4), Inches(3))
    pic.rotation = 90
    pic._element.nvPicPr.cNvPr.set("descr", "alt")
    assert of(lint(cli, prs, tmp_path), "stretched-image") == []


def test_R1_1_rot30_stretched_image_flagged(cli, tmp_path):
    """Critic finding 1: a 4:3 image in an 8x3 in frame rotated 30 deg is 2x stretched and was
    skipped as 'free rotation'."""
    prs = wide()
    s = titled(prs, "rot30")
    pic = s.shapes.add_picture(str(png(tmp_path, "a.png", 400, 300)), Inches(2), Inches(2),
                               Inches(8), Inches(3))
    pic.rotation = 30
    hits = of(lint(cli, prs, tmp_path), "stretched-image")
    assert [h["shape_id"] for h in hits] == [pic.shape_id], hits


def test_R1_1_rot90_stretched_image_flagged(cli, tmp_path):
    """Critic finding 1: the frame's own w:h is the drawn aspect at 90 deg as well, so a 2x
    stretched frame is flagged (and not 'corrected' by swapping w and h)."""
    prs = wide()
    s = titled(prs, "rot90 stretched")
    pic = s.shapes.add_picture(str(png(tmp_path, "a.png", 400, 300)), Inches(2), Inches(2),
                               Inches(8), Inches(3))
    pic.rotation = 90
    assert len(of(lint(cli, prs, tmp_path), "stretched-image")) == 1


# --------------------------------------------------------------------------- 2 low-contrast

def _white_on_white_slide(prs, tmp_path):
    s = titled(prs, None, LAYOUT_BLANK)
    s.background.fill.solid()
    s.background.fill.fore_color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    tb = s.shapes.add_textbox(Inches(1), Inches(1), Inches(8), Inches(1))
    run = tb.text_frame.paragraphs[0].add_run()
    run.text = "White on navy"
    run.font.size = Pt(28)
    run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    return s, tb


def _move_navy_rect(prs, s, target):
    """Draw a full-slide navy rectangle and move it onto the layout or master."""
    r = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
    r.fill.solid()
    r.fill.fore_color.rgb = RGBColor(0x10, 0x20, 0x50)
    el = r._element
    el.getparent().remove(el)
    owner = s.slide_layout if target == "layout" else s.slide_layout.slide_master
    owner.shapes._spTree.append(el)
    return owner


def test_R1_2_control_white_on_white_flagged(cli, tmp_path):
    """Critic finding 2 (control): white text, white slide background, nothing painted
    beneath: the rule still fires."""
    prs = wide()
    _white_on_white_slide(prs, tmp_path)
    assert len(of(lint(cli, prs, tmp_path), "low-contrast")) == 1


@pytest.mark.parametrize("target", ["layout", "master"])
def test_R1_2_layout_or_master_shape_underneath_is_unknown_colour(cli, tmp_path, target):
    """Critic finding 2 (fx/contrast_layout.pptx): white text over a navy full-slide shape that
    lives on the layout or master is fine; the rule must not assume the slide background."""
    prs = wide()
    s, _ = _white_on_white_slide(prs, tmp_path)
    _move_navy_rect(prs, s, target)
    assert of(lint(cli, prs, tmp_path), "low-contrast") == []


def test_R1_2_master_shape_hidden_by_layout_does_not_count(cli, tmp_path):
    """Critic finding 2: a master shape the layout hides (showMasterSp=0) paints nothing, so
    the white-on-white text is flagged again."""
    prs = wide()
    s, _ = _white_on_white_slide(prs, tmp_path)
    _move_navy_rect(prs, s, "master")
    s.slide_layout._element.set("showMasterSp", "0")
    assert len(of(lint(cli, prs, tmp_path), "low-contrast")) == 1


# --------------------------------------------------------------------------- 3 no-title

def _three_slide_deck():
    prs = wide()
    for i in range(2):
        titled(prs, f"Section {i + 1}")
    return prs


def test_R1_3_last_slide_content_with_big_number_is_flagged(cli, tmp_path):
    """Critic finding 3 (fx/notitle_last_kpi.pptx): the last slide is a content slide (60 pt KPI
    plus a sentence), not a closing slide: no-title must fire."""
    prs = _three_slide_deck()
    s = titled(prs, None, LAYOUT_BLANK)
    add_textbox(s, 5, 3, 3, 1.5, ["42%"], size=60)
    add_textbox(s, 1, 5, 11, 1.5, ["of customers renewed after the pilot; churn fell in every "
                                   "region we measured."], size=18)
    hits = of(lint(cli, prs, tmp_path), "no-title")
    assert [h["slide"] for h in hits] == [3], hits


def test_R1_3_sparse_closing_slide_stays_exempt(cli, tmp_path):
    """Critic finding 3 (W43 S29 / W38 S1 must stay exempt): a closing slide with one big line
    and a page number, or a cover with a few short lines, is not flagged."""
    prs = _three_slide_deck()
    s = titled(prs, None, LAYOUT_BLANK)
    add_textbox(s, 1, 3, 8, 1.5, ["Thank You"], size=88)
    add_textbox(s, 9, 7.05, 0.5, 0.3, ["3"], size=10)
    assert of(lint(cli, prs, tmp_path), "no-title") == []


def test_R1_3_sparse_cover_with_short_lines_stays_exempt(cli, tmp_path):
    """Critic finding 3: cover slide, title-like 44 pt text plus two short subtitle lines."""
    prs = wide()
    s = titled(prs, None, LAYOUT_BLANK)
    add_textbox(s, 1, 2, 10, 1.5, ["Off-grid washing:", "Samsung WD90T534DBW"], size=44)
    add_textbox(s, 1, 3.95, 10, 0.5, ["Drive Systems project · progress w38"], size=22)
    add_textbox(s, 1, 4.5, 10, 0.5, ["Analysis of product · coaching 16 Sep 2026"], size=16)
    titled(prs, "Next")
    assert of(lint(cli, prs, tmp_path), "no-title", slide=1) == []


# --------------------------------------------------------------------------- 4 H22 font face

def _weight(hit):
    from fontTools.ttLib import TTCollection, TTFont
    path, num = hit
    f = (TTCollection(str(path), lazy=True).fonts[num] if path.suffix.lower() in (".ttc", ".otc")
         else TTFont(str(path), lazy=True))
    return f["OS/2"].usWeightClass


@pytest.mark.parametrize("family", ["Avenir Next", "Hiragino Sans", "Helvetica Neue", "Calibri",
                                    "Arial", "Optima", "Gill Sans"])
def test_R1_4_regular_and_bold_pick_closest_weights(family):
    """Critic finding 4 (font_face_check.py): families indexed by typographic name (nameID 16)
    were matched to the wrong subfamily (Avenir Next -> Demi Bold, Hiragino Sans -> W0).
    Regular must resolve to weight 400 and bold to >= 700."""
    from deckkit import lint as L
    reg, bold = L.find_font_file(family), L.find_font_file(family, bold=True)
    if reg is None or bold is None:
        pytest.skip(f"{family} not installed")
    assert _weight(reg) == 400, reg
    assert _weight(bold) >= 700, bold


def test_R1_4_index_picks_weight_closest_to_target(monkeypatch):
    """Critic finding 4: with several faces in one typographic family the weight nearest to
    400 (regular) or 700 (bold) wins, whatever the file order."""
    from deckkit import lint as L
    faces = [(300, Path("light"), 0), (600, Path("demi"), 0), (400, Path("regular"), 0),
             (800, Path("heavy"), 0), (700, Path("bold"), 0)]
    monkeypatch.setattr(L, "_FONT_INDEX", {("zz test family", False): faces,
                                           ("zz test family", True): [(400, Path("ital"), 0)]})
    assert L.find_font_file("ZZ Test Family")[0] == Path("regular")
    assert L.find_font_file("ZZ Test Family", bold=True)[0] == Path("bold")
    assert L.find_font_file("ZZ Test Family", italic=True)[0] == Path("ital")


def test_R1_4_powerpoint_bundled_fonts_are_searched():
    """Critic limitation: PowerPoint.app's bundled DFonts folder is a font dir."""
    from deckkit import lint as L
    assert L.POWERPOINT_FONTS in L.font_dirs()


def test_R1_4_theme_fonts_resolved_for_runs_without_latin(tmp_path):
    """Critic limitation: +mn-lt / +mj-lt and runs with no a:latin resolve to the slide's theme
    fonts (the python-pptx default template uses Calibri), titles to the heading font; +mn-ea
    stays unresolved when the theme leaves ea empty."""
    from deckkit import lint as L
    prs = new_prs()
    s = titled(prs, "Title")
    tb = add_textbox(s, 1, 2, 4, 1, ["plain"], size=18)
    r = tb.text_frame.paragraphs[0].runs[0]
    lat = r._r.get_or_add_rPr().makeelement("{%s}latin" % A, {"typeface": "+mj-lt"})
    r._r.rPr.append(lat)
    theme = L.theme_fonts(tb)
    assert theme.get("mn-lt") and theme.get("mj-lt")
    segs, _ = L.para_segments(tb.text_frame.paragraphs[0]._p, tb._element, 18, theme)
    assert segs[0][3][0] == (theme["mj-lt"], False, False)
    title = s.shapes.title
    segs, _ = L.para_segments(title.text_frame.paragraphs[0]._p, title._element, 18, theme)
    assert segs[0][3][0] == (theme["mj-lt"], False, False)
    assert L._typeface(None, "ea", "mn-ea", {"mn-lt": "Calibri"}) is None


# --------------------------------------------------------------------------- 5 off-slide flip

def _bleed_deck(tmp_path, half, x, flip):
    prs = wide()
    s = titled(prs, "bleed")
    pic = s.shapes.add_picture(str(png(tmp_path, "t.png", 200, 100, half=half)), Inches(x),
                               Inches(3), Inches(6), Inches(3))
    pic._element.nvPicPr.cNvPr.set("descr", "alt")
    if flip:
        pic._element.spPr.find("{%s}xfrm" % A).set("flipH", "1")
    return prs, pic


def test_R1_5_flipped_transparent_bleed_still_flagged(cli, tmp_path):
    """Critic finding 5 (fx/offslide_flip.pptx): frame x=-3..3 in, opaque pixels in the right
    half. Unflipped they sit on the slide (bleed exempt); with flipH they are drawn at -3..0 in,
    off the slide, so the exemption must not apply and off-slide fires."""
    prs, pic = _bleed_deck(tmp_path, half="left", x=-3.0, flip=True)
    hits = of(lint(cli, prs, tmp_path), "off-slide")
    assert [h["shape_id"] for h in hits] == [pic.shape_id], hits


def test_R1_5_unflipped_transparent_bleed_stays_exempt(cli, tmp_path):
    """Critic finding 5 (control): same picture without flip: opaque right half is on the slide,
    the transparent margin bleeds off, no finding."""
    prs, _ = _bleed_deck(tmp_path, half="left", x=-3.0, flip=False)
    assert of(lint(cli, prs, tmp_path), "off-slide") == []


def test_R1_5_flip_moves_opaque_half_onto_slide(cli, tmp_path):
    """Critic finding 5: frame 10.333..16.333 in (slide is 13.333 wide), opaque left half on the
    slide when unflipped (exempt); with flipH the opaque half is drawn off the right edge and
    fires."""
    prs, pic = _bleed_deck(tmp_path, half="right", x=10.333, flip=True)
    hits = of(lint(cli, prs, tmp_path), "off-slide")
    assert [h["shape_id"] for h in hits] == [pic.shape_id], hits
    prs, _ = _bleed_deck(tmp_path, half="right", x=10.333, flip=False)
    assert of(lint(cli, prs, tmp_path, "d2.pptx"), "off-slide") == []
