"""Regression tests for lint bugs found on a real deck (prototype phase)."""
import json

import pymupdf
from pptx.util import Inches

from conftest import LAYOUT_BLANK, add_textbox, make_png, new_prs


def blank_deck(tmp_path, name, fill):
    prs = new_prs()
    png = make_png(tmp_path / f"{name}.png", 400, 300)
    fill(prs, png)
    path = tmp_path / f"{name}.pptx"
    prs.save(str(path))
    return path


def blank_slide(prs):
    return prs.slides.add_slide(prs.slide_layouts[LAYOUT_BLANK])


def rules(findings, rule):
    return [f for f in findings if f["rule"] == rule]


# --------------------------------------------------------------------------- --json + --png-dir

def test_json_with_png_dir_is_one_json_object(deck, tmp_path):
    def fill(prs, png):
        s = blank_slide(prs)
        add_textbox(s, 0.5, 1.8, 6.0, 1.0, ["Body"], name="Body")
        s.shapes.add_textbox(Inches(8.0), Inches(2.0), Inches(4.0), Inches(1.0)).text_frame.text = "Off"
    src = blank_deck(tmp_path, "deck", fill)
    pngdir = tmp_path / "png"
    pngdir.mkdir()
    make_png(pngdir / "deck-01.png", 40, 30)
    r = deck("lint", src, "--json", "--png-dir", pngdir)
    assert r.rc in (0, 1), r
    data = json.loads(r.out)                      # strict: no stray lines after the JSON
    assert set(data) == {"findings", "flagged_pngs"}
    assert [p.replace("\\", "/").rsplit("/", 1)[-1] for p in data["flagged_pngs"]] == ["deck-01.png"]
    assert rules(data["findings"], "off-slide")


def test_text_output_with_png_dir_lists_paths_after_findings(deck, tmp_path):
    src = blank_deck(tmp_path, "deck", lambda prs, png: blank_slide(prs))   # no-title warn
    pngdir = tmp_path / "png"
    pngdir.mkdir()
    make_png(pngdir / "deck-01.png", 40, 30)
    r = deck("lint", src, "--png-dir", pngdir)
    lines = r.out.strip().splitlines()
    assert "no-title" in lines[0] and lines[-1].endswith("deck-01.png"), r.out


# --------------------------------------------------------------------------- flagged slides

def test_small_font_alone_does_not_flag_png(deck, tmp_path):
    def fill(prs, png):
        for k in (1, 2):
            s = blank_slide(prs)
            add_textbox(s, 0.5, 0.3, 8.0, 1.0, [f"Title {k}"], size=28, name="T")
            add_textbox(s, 0.5, 3.0, 8.0, 1.0, ["tiny print"], size=8, name="Fine")
        # slide 3 has no title: a real warn
        s = blank_slide(prs)
        add_textbox(s, 0.5, 3.0, 8.0, 1.0, ["Untitled body"], size=18, name="Body")
    src = blank_deck(tmp_path, "deck", fill)
    pngdir = tmp_path / "png"
    pngdir.mkdir()
    for k in (1, 2, 3):
        make_png(pngdir / f"deck-{k:02d}.png", 40, 30)
    r = deck("lint", src, "--json", "--png-dir", pngdir)
    data = json.loads(r.out)
    assert len(rules(data["findings"], "small-font")) == 2      # still reported ...
    assert [p.rsplit("/", 1)[-1] for p in data["flagged_pngs"]] == ["deck-03.png"]   # ... not flagged


# --------------------------------------------------------------------------- no-title

def test_textbox_title_in_top_band_counts_as_title(deck, tmp_path):
    def fill(prs, png):
        s = blank_slide(prs)
        add_textbox(s, 0.5, 0.3, 9.0, 0.9, ["Deck title as a text box"], size=28, name="T")
        add_textbox(s, 0.5, 3.0, 9.0, 1.0, ["Body"], size=18, name="Body")
    r = deck("lint", blank_deck(tmp_path, "tb", fill), "--json")
    assert not rules(json.loads(r.out), "no-title")


def test_small_or_low_textbox_is_not_a_title(deck, tmp_path):
    def small_top(prs, png):
        add_textbox(blank_slide(prs), 0.5, 0.3, 9.0, 0.5, ["Small text at the top"], size=12)

    def large_low(prs, png):
        add_textbox(blank_slide(prs), 0.5, 1.8, 9.0, 1.0, ["Large text at 24%"], size=28)
    for name, fill in (("small", small_top), ("low", large_low)):
        r = deck("lint", blank_deck(tmp_path, name, fill), "--json")
        assert rules(json.loads(r.out), "no-title"), name


# --------------------------------------------------------------------------- overflow-pdf ownership

def pdf_with_text(path, prs, items):
    """One page of the deck's size; items: [(text, x_in, baseline_y_in, size_pt)]."""
    doc = pymupdf.open()
    page = doc.new_page(width=prs.slide_width / 12700, height=prs.slide_height / 12700)
    for text, x, y, size in items:
        page.insert_text((x * 72, y * 72), text, fontsize=size)
    doc.save(str(path))
    return path


def label_deck(tmp_path, with_picture):
    prs = new_prs()
    s = blank_slide(prs)
    add_textbox(s, 0.5, 2.0, 3.0, 0.6, ["3.766 kWh"], size=18, name="Label", autofit_off=True)
    add_textbox(s, 0.5, 0.2, 9.0, 0.8, ["Title"], size=28, name="T")
    if with_picture:
        s.shapes.add_picture(str(make_png(tmp_path / "p.png", 40, 30)), Inches(5.5), Inches(3.0),
                             Inches(3.5), Inches(2.5)).name = "Chart"
    path = tmp_path / "labels.pptx"
    prs.save(str(path))
    return path, prs


def test_overflow_pdf_ignores_copy_of_text_drawn_inside_picture(deck, tmp_path):
    src, prs = label_deck(tmp_path, with_picture=True)
    pdf = pdf_with_text(tmp_path / "l.pdf", prs, [("Title", 0.7, 0.8, 28),
                                                  ("3.766 kWh", 0.7, 2.4, 18),     # in its box
                                                  ("3.766 kWh", 6.5, 4.0, 18)])    # in the picture
    r = deck("lint", src, "--json", "--pdf", pdf)
    assert not rules(json.loads(r.out), "overflow-pdf"), r.out


def test_overflow_pdf_still_flags_extra_copy_off_the_page(deck, tmp_path):
    src, prs = label_deck(tmp_path, with_picture=False)
    pdf = pdf_with_text(tmp_path / "l.pdf", prs, [("Title", 0.7, 0.8, 28),
                                                  ("3.766 kWh", 0.7, 2.4, 18),
                                                  ("3.766 kWh", 9.4, 4.0, 18)])    # runs off the page
    r = deck("lint", src, "--json", "--pdf", pdf)
    assert rules(json.loads(r.out), "overflow-pdf"), r.out


def test_overflow_pdf_spill_not_rendered_in_box_is_still_blamed(deck, tmp_path):
    src, prs = label_deck(tmp_path, with_picture=False)
    pdf = pdf_with_text(tmp_path / "l.pdf", prs, [("Title", 0.7, 0.8, 28),
                                                  ("3.766 kWh", 3.9, 2.4, 18)])    # past box edge
    r = deck("lint", src, "--json", "--pdf", pdf)
    hits = rules(json.loads(r.out), "overflow-pdf")
    assert hits and hits[0]["shape_id"] is not None, r.out
