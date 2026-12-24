"""Regression tests for critic round 2 on the slice C lint rules (low findings): stretched-image
on SVG pictures, localized font family names, no-title on a closing slide followed by backup
slides, size inheritance of placeholder text, font folder list. Fixtures are built in tmp_path."""
import os
from pathlib import Path

import pytest
from lxml import etree
from pptx.opc.package import Part
from pptx.opc.packuri import PackURI
from pptx.util import Inches

from conftest import LAYOUT_BLANK, LAYOUT_TITLE_CONTENT, add_textbox
from test_harden2_common import cli  # noqa: F401
from test_lint_r1_regress import lint, of, png, titled, wide

A = "http://schemas.openxmlformats.org/drawingml/2006/main"
P = "http://schemas.openxmlformats.org/presentationml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
RT_IMAGE = R_NS + "/image"
ASVG = "http://schemas.microsoft.com/office/drawing/2016/SVG/main"
SVG_EXT_URI = "{96DAC541-7B7A-43D3-8B79-37D633B846F1}"


# --------------------------------------------------------------------------- 1 SVG pictures

def _svg_pic_deck(tmp_path, svg_attrs, frame=(4, 2), fallback=(100, 100)):
    """One picture, frame w x h inches, a square PNG fallback and an svgBlip with the given
    root attributes (the form PowerPoint writes)."""
    prs = wide()
    s = titled(prs, "svg")
    pic = s.shapes.add_picture(str(png(tmp_path, "fb.png", *fallback)), Inches(1), Inches(2),
                               Inches(frame[0]), Inches(frame[1]))
    svg = (f'<svg xmlns="http://www.w3.org/2000/svg" {svg_attrs}>'
           f'<rect width="10" height="10"/></svg>').encode()
    part = Part(PackURI("/ppt/media/imageR2_1.svg"), "image/svg+xml", s.part.package, svg)
    rid = s.part.relate_to(part, RT_IMAGE)
    blip = pic._element.blipFill.find(f"{{{A}}}blip")
    blip.append(etree.fromstring(
        f'<a:extLst xmlns:a="{A}" xmlns:r="{R_NS}"><a:ext uri="{SVG_EXT_URI}">'
        f'<asvg:svgBlip xmlns:asvg="{ASVG}" r:embed="{rid}"/></a:ext></a:extLst>'))
    return prs


@pytest.mark.parametrize("attrs", ['viewBox="0 0 200 100"', 'width="200" height="100"',
                                   'width="10cm" height="5cm"', 'viewBox="0,0,20,10" width="1"'])
def test_R2_1_svg_matching_frame_not_stretched(cli, tmp_path, attrs):
    """Round 2 finding 1 (svgfb_out.pptx): the PNG next to an svgBlip is a fallback, its aspect
    (here 1:1 in a 2:1 frame) is not the picture's. The SVG says 2:1, so nothing fires."""
    assert of(lint(cli, _svg_pic_deck(tmp_path, attrs), tmp_path), "stretched-image") == []


def test_R2_1_svg_really_stretched_still_flagged(cli, tmp_path):
    """Control: a 1:1 SVG in a 2:1 frame is distorted; the SVG's size is what is measured."""
    hits = of(lint(cli, _svg_pic_deck(tmp_path, 'viewBox="0 0 100 100"'), tmp_path),
              "stretched-image")
    assert len(hits) == 1 and "1.00:1" in hits[0]["msg"], hits


@pytest.mark.parametrize("attrs", ["", 'width="100%" height="50%"', 'width="1em" height="2em"',
                                   'viewBox="0 0 0 0"'])
def test_R2_1_svg_unknown_size_skipped(cli, tmp_path, attrs):
    """An SVG without a usable size is skipped (the PNG fallback must not be measured)."""
    assert of(lint(cli, _svg_pic_deck(tmp_path, attrs), tmp_path), "stretched-image") == []


def test_R2_1_svg_size_parser():
    from deckkit import lint as L
    assert L.svg_size(b'<svg xmlns="http://www.w3.org/2000/svg" viewBox="5 5 30 10"/>') == (30, 10)
    assert L.svg_size(b'<svg xmlns="http://www.w3.org/2000/svg" width="1in" height="48px"/>') \
        == (96, 48)
    assert L.svg_size(b"not xml") is None
    assert L.svg_size(b'<html xmlns="http://www.w3.org/1999/xhtml" width="3" height="4"/>') is None


# --------------------------------------------------------------------------- 2 localized names

def _make_font(path, names):
    """Minimal TrueType font whose name table holds the given (string, nameID, langID) records
    on the Windows platform."""
    from fontTools.fontBuilder import FontBuilder
    from fontTools.pens.ttGlyphPen import TTGlyphPen
    fb = FontBuilder(1000, isTTF=True)
    fb.setupGlyphOrder([".notdef", "A"])
    fb.setupCharacterMap({65: "A", 0x7535: "A"})      # 电 shares the glyph
    pen = TTGlyphPen(None)
    pen.moveTo((0, 0)), pen.lineTo((0, 700)), pen.lineTo((500, 700)), pen.closePath()
    glyph = pen.glyph()
    fb.setupGlyf({".notdef": glyph, "A": glyph})
    fb.setupHorizontalMetrics({".notdef": (500, 0), "A": (600, 0)})
    fb.setupHorizontalHeader(ascent=800, descent=-200)
    fb.setupNameTable({"familyName": "R2 Test Sans", "styleName": "Regular"})
    fb.setupOS2()
    fb.setupPost()
    for text, name_id, lang in names:
        fb.font["name"].setName(text, name_id, 3, 1, lang)
    fb.save(str(path))
    return path


@pytest.fixture
def font_folder(tmp_path, monkeypatch):
    """A one-folder font search path with a fresh index."""
    from deckkit import lint as L
    d = tmp_path / "fonts"
    d.mkdir()
    monkeypatch.setattr(L, "font_dirs", lambda: [d])
    monkeypatch.setattr(L, "_FONT_INDEX", None)
    monkeypatch.setattr(L, "_FONT_METRICS", {})
    yield d


def test_R2_2_localized_family_names_are_indexed(font_folder):
    """Round 2 finding 2: a font installed as 微软雅黑 / 游ゴシック is found under its English,
    Chinese, Japanese and typographic names alike (case-insensitive)."""
    from deckkit import lint as L
    _make_font(font_folder / "r2.ttf", [("微软雅黑", 1, 0x804), ("游ゴシック", 1, 0x411),
                                        ("等线 Pro", 16, 0x804)])
    want = font_folder / "r2.ttf"
    for fam in ("R2 Test Sans", "微软雅黑", "游ゴシック", "等线 pro"):
        hit = L.find_font_file(fam)
        assert hit is not None and hit[0] == want, fam
    assert L.find_font_file("No Such Family") is None


def test_R2_2_installed_localized_font_matches_english_name():
    """Round 2 finding 2 on the real machine: 微软雅黑 and Microsoft YaHei are the same file."""
    from deckkit import lint as L
    eng = L.find_font_file("Microsoft YaHei")
    if eng is None:
        pytest.skip("Microsoft YaHei not installed")
    assert L.find_font_file("微软雅黑") == eng


def test_R2_2_localized_ea_font_gives_real_glyph_width(font_folder):
    """Round 2 finding 2 (cjk_ea_local.pptx): a theme ea font named in Chinese resolves to its
    file, so a CJK character is measured with the real advance (0.6 em here) instead of the flat
    1.0 em CJK estimate; an unknown name keeps the flat estimate."""
    from deckkit import lint as L
    _make_font(font_folder / "r2.ttf", [("微软雅黑", 1, 0x804)])
    assert L.seg_em("电", False, (None, ("微软雅黑", False, False))) == pytest.approx(0.6)
    assert L.seg_em("电", False, (None, ("没有这个字体", False, False))) == 1.0


# --------------------------------------------------------------------------- 5 font folders

def test_R2_5_font_dirs_have_no_duplicate_real_folder(tmp_path, monkeypatch):
    """Round 2 finding 5: a folder reachable twice (symlink) is listed once."""
    from deckkit import lint as L
    lib = tmp_path / "Library"
    (lib / "Group Containers/UBF8T346G9.Office/FontCache/4/CloudFonts").mkdir(parents=True)
    os.symlink(lib / "Group Containers/UBF8T346G9.Office/FontCache/4/CloudFonts", lib / "Fonts")
    monkeypatch.setenv("HOME", str(tmp_path))
    dirs = L.font_dirs()
    real = [os.path.realpath(d) for d in dirs]
    assert len(real) == len(set(real))
    assert sum(os.path.realpath(d) == os.path.realpath(lib / "Fonts") for d in dirs) == 1


def test_R2_5_office_cloud_fonts_dir_listed(tmp_path, monkeypatch):
    """Round 2 finding 5: the Office per-user cloud font cache (any cache version) is scanned
    when present, and only then."""
    from deckkit import lint as L
    cloud = tmp_path / "Library/Group Containers/UBF8T346G9.Office/FontCache/4/CloudFonts"
    monkeypatch.setenv("HOME", str(tmp_path))
    assert cloud not in L.font_dirs()
    cloud.mkdir(parents=True)
    assert cloud in L.font_dirs()


@pytest.mark.parametrize("dfonts", sorted(Path("/Applications").glob("Microsoft */Contents/Resources/DFonts"))
                         or [pytest.param(None, marks=pytest.mark.skip("no Office app installed"))])
def test_R2_5_office_app_bundle_fonts_listed(dfonts):
    """Round 2 finding 5: every installed Office app's bundled DFonts is a font folder (same
    folder in several apps counted once by real path)."""
    from deckkit import lint as L
    assert os.path.realpath(dfonts) in {os.path.realpath(d) for d in L.font_dirs()}


def test_R2_5_nested_font_folders_scanned_once(font_folder, monkeypatch):
    """Round 2 finding 5: /System/Library/Fonts contains Supplemental and both are listed; a
    font file under both is indexed once, not twice."""
    from deckkit import lint as L
    sub = font_folder / "Supplemental"
    sub.mkdir()
    _make_font(sub / "r2.ttf", [])
    monkeypatch.setattr(L, "font_dirs", lambda: [font_folder, sub])
    faces = L._font_index()[("r2 test sans", False)]
    assert len(faces) == 1, faces


# --------------------------------------------------------------------------- 3 no-title

def _deck_with_closing(closing_text, size, backup_titles, middle=False):
    prs = wide()
    titled(prs, "Findings")
    titled(prs, "Results")
    s = titled(prs, None, LAYOUT_BLANK)
    add_textbox(s, 1, 3, 10, 1.5, [closing_text], size=size)
    for t in backup_titles:
        titled(prs, t)
    return prs


def test_R2_3_thank_you_before_backup_slides_not_flagged(cli, tmp_path):
    """Round 2 finding 3 (Battery slides - Yu.pptx): a "Thank You" slide followed by backup
    slides is the closing slide; it is not flagged although it is not the last one."""
    prs = _deck_with_closing("Thank You", 88, ["Backup: cell data", "Backup: test set-up"])
    assert of(lint(cli, prs, tmp_path), "no-title") == []


def test_R2_3_slide_before_backup_divider_not_flagged(cli, tmp_path):
    """The sparse slide just before the first Backup / Appendix slide is the closing slide even
    when its wording is not a closing phrase."""
    prs = _deck_with_closing("Next steps", 60, ["Appendix A: data", "Appendix B: set-up"])
    assert of(lint(cli, prs, tmp_path), "no-title") == []


def test_R2_3_closing_phrase_exempt_when_backups_are_untagged(cli, tmp_path):
    """A closing phrase is enough even if the slides after it do not say backup / appendix."""
    prs = _deck_with_closing("Questions?", 60, ["Extra curves", "More curves"])
    assert of(lint(cli, prs, tmp_path), "no-title") == []


def test_R2_3_sparse_middle_slide_without_backup_is_flagged(cli, tmp_path):
    """Control: the same sparse big-text slide in the middle of a deck with no closing phrase and
    no backup block after it is still a title-less slide."""
    prs = _deck_with_closing("Next steps", 60, ["More results", "Even more results"])
    assert [h["slide"] for h in of(lint(cli, prs, tmp_path), "no-title")] == [3]


def test_R2_3_content_slide_before_backup_is_flagged(cli, tmp_path):
    """Control: the slide before the backup block must still be sparse; a big number plus a long
    sentence is a content slide and is flagged."""
    prs = _deck_with_closing("42%", 60, ["Backup: data"])
    s = prs.slides[2]
    add_textbox(s, 1, 5, 11, 1.5, ["of customers renewed after the pilot; churn fell in every "
                                   "region we measured."], size=18)
    assert [h["slide"] for h in of(lint(cli, prs, tmp_path), "no-title")] == [3]


def test_R2_3_backup_marker_on_first_slide_ignored(cli, tmp_path):
    """Slide 1 is never a backup start: a cover headed "Appendix ..." does not exempt slide 0."""
    from deckkit import lint as L
    prs = wide()
    titled(prs, "Appendix overview")
    titled(prs, "Body")
    s = prs.slides[0]
    slides = [L.Slide(i, sl, prs, 2) for i, sl in enumerate(prs.slides, 1)]
    assert L.backup_start(slides, {}) is None


# --------------------------------------------------------------------------- 4 size inheritance

BODY_TEXT = ["Line one", "Line two", "Line three", "Line four"]


def _body_deck(master_sz=None, layout_sz=None, body_h=1.0):
    """Title+Content slide whose body placeholder has autofit off and no run sizes: four short
    lines in an 8 x body_h in box. 14 pt fits (~0.96 in), 18 pt needs ~1.2 in, 32 pt ~2.1 in."""
    prs = wide()
    if master_sz:
        d = prs.slide_master._element.find(f".//{{{P}}}bodyStyle/{{{A}}}lvl1pPr/{{{A}}}defRPr")
        d.set("sz", str(master_sz * 100))
    if layout_sz:
        ph = [p for p in prs.slide_layouts[LAYOUT_TITLE_CONTENT].placeholders
              if p.placeholder_format.idx == 1][0]
        ls = ph._element.find(f".//{{{A}}}lstStyle")
        ls.append(etree.fromstring(
            f'<a:lvl1pPr xmlns:a="{A}"><a:defRPr sz="{layout_sz * 100}"/></a:lvl1pPr>'))
    s = prs.slides.add_slide(prs.slide_layouts[LAYOUT_TITLE_CONTENT])
    s.shapes.title.text = "Body size"
    body = s.placeholders[1]
    body.left, body.top, body.width, body.height = Inches(1), Inches(2), Inches(8), Inches(body_h)
    body.text_frame.text = "\n".join(BODY_TEXT)
    from pptx.enum.text import MSO_AUTO_SIZE
    body.text_frame.auto_size = MSO_AUTO_SIZE.NONE
    return prs


def test_R2_4_small_master_body_size_not_an_overflow(cli, tmp_path):
    """Round 2 finding 4: the master's bodyStyle says 14 pt, the runs set none; the estimate
    must use 14 pt (fits), not the 18 pt default (would need ~1.2 in)."""
    assert of(lint(cli, _body_deck(master_sz=14), tmp_path), "overflow-est") == []


def test_R2_4_large_master_body_size_overflow_found(cli, tmp_path):
    """The same inheritance finds a true overflow: master bodyStyle 32 pt, four lines in a 1 in
    box (the old 18 pt default needs only ~1.2 in and stayed under the tolerance)."""
    assert len(of(lint(cli, _body_deck(master_sz=32), tmp_path), "overflow-est")) == 1


def test_R2_4_layout_placeholder_overrides_master(cli, tmp_path):
    """Chain order slide -> layout -> master: layout placeholder 10 pt beats master 32 pt."""
    prs = _body_deck(master_sz=32, layout_sz=10)
    assert of(lint(cli, prs, tmp_path), "overflow-est") == []


def test_R2_4_shape_list_style_beats_layout(cli, tmp_path):
    """The shape's own lstStyle is nearer than the layout: 32 pt there still overflows."""
    prs = _body_deck(master_sz=10, layout_sz=10)
    body = prs.slides[0].placeholders[1]
    ls = body._element.find(f".//{{{A}}}lstStyle")
    ls.append(etree.fromstring(f'<a:lvl1pPr xmlns:a="{A}"><a:defRPr sz="3200"/></a:lvl1pPr>'))
    assert len(of(lint(cli, prs, tmp_path), "overflow-est")) == 1


def test_R2_4_textbox_uses_presentation_default_text_style(cli, tmp_path):
    """A plain text box without sizes takes the presentation's defaultTextStyle (10 pt here,
    so four lines fit a 1 in box) and 18 pt when none says otherwise (they do not)."""
    def deck(default_sz):
        prs = wide()
        s = titled(prs, "Default text style")
        tb = add_textbox(s, 1, 2, 8, 1.0, BODY_TEXT, size=None, autofit_off=True)
        if default_sz:
            d = prs.part._element.find(f"{{{P}}}defaultTextStyle/{{{A}}}lvl1pPr/{{{A}}}defRPr")
            d.set("sz", str(default_sz * 100))
        return prs
    assert len(of(lint(cli, deck(None), tmp_path), "overflow-est")) == 1
    assert of(lint(cli, deck(10), tmp_path, "d2.pptx"), "overflow-est") == []


def test_R2_4_inherited_sizes_chain_order():
    """inherited_sizes returns layout ph, master ph, master text style, defaultTextStyle."""
    from deckkit import lint as L
    prs = _body_deck(master_sz=32, layout_sz=10)
    chain = L.inherited_sizes(prs.slides[0].placeholders[1])
    sizes = [L._lvl_size(c, 1) for c in chain]
    assert sizes[0] == 10 and 32 in sizes and sizes[-1] == 18, sizes
