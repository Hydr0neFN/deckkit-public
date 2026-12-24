"""Acceptance: extract (E1-E5)."""
import json
import re
import zipfile

from pptx import Presentation

from conftest import (EMU_IN, add_basic_slide, add_textbox, build_basic_deck, build_rich_deck,
                      make_png, new_prs)

HEAD = re.compile(r"^## S(\d+)\b")
SHAPE = re.compile(r'^(\s*)#(\d+) "([^"]*)"(.*)$')
GEOM = re.compile(r"\((-?[\d.]+),(-?[\d.]+) ([\d.]+)x([\d.]+)\)")


def parse_md(text):
    """{slide_no: {"title": str|None, "shapes": {id: (indent, name, rest)}, "lines": [...]}}"""
    slides, cur = {}, None
    for line in text.splitlines():
        m = HEAD.match(line)
        if m:
            cur = slides.setdefault(int(m.group(1)), {"title": None, "shapes": {}, "lines": []})
            continue
        if cur is None:
            continue
        cur["lines"].append(line)
        if line.startswith("title:") and cur["title"] is None:
            cur["title"] = line[len("title:"):].strip()
        m = SHAPE.match(line)
        if m:
            cur["shapes"][int(m.group(2))] = (len(m.group(1)), m.group(3), m.group(4))
    return slides


def _extract(deck, tmp_path, src, *extra):
    md = tmp_path / "deck.md"
    r = deck("extract", src, "-o", md, *extra)
    assert r.rc == 0, r
    return md.read_text(encoding="utf-8")


def test_E1_slides_titles_shapes_geometry(deck, tmp_path):
    png = make_png(tmp_path / "p.png", 300, 200)
    prs = new_prs()
    for k in range(1, 4):
        s = add_basic_slide(prs, k)
        add_textbox(s, 1.234, 5.678, 2.5, 0.75, [f"extra {k}"], name=f"Extra {k}")
    prs.slides[2].shapes.add_picture(str(png), 7_000_000, 1_000_000, width=1_500_000).name = "Pic"
    src = tmp_path / "in.pptx"
    prs.save(str(src))

    md = parse_md(_extract(deck, tmp_path, src))
    prs = Presentation(str(src))
    assert sorted(md) == [1, 2, 3]
    for n, slide in enumerate(prs.slides, 1):
        got = md[n]
        assert got["title"] == slide.shapes.title.text
        assert set(got["shapes"]) == {sh.shape_id for sh in slide.shapes}
        for sh in slide.shapes:
            indent, name, rest = got["shapes"][sh.shape_id]
            assert name == sh.name
            m = GEOM.search(rest)
            assert m, f"no geometry for #{sh.shape_id}: {rest!r}"
            x, y, w, h = map(float, m.groups())
            for val, emu in ((x, sh.left), (y, sh.top), (w, sh.width), (h, sh.height)):
                assert abs(val - emu / EMU_IN) <= 0.01, (sh.name, val, emu / EMU_IN)
    # dominant run size of an explicit-size text box
    body = [v for v in md[1]["shapes"].values() if v[1] == "Body 1"][0]
    assert "18pt" in body[2]


def _line_of(lines, needle):
    hits = [l for l in lines if needle in l]
    assert hits, f"{needle!r} not in output"
    return hits[0]


def _indent(line):
    return len(line) - len(line.lstrip())


def test_E2_bullet_levels_by_indentation(deck, tmp_path):
    src = build_rich_deck(tmp_path / "in.pptx", make_png(tmp_path / "p.png", 300, 200))
    lines = parse_md(_extract(deck, tmp_path, src))[1]["lines"]
    l0, l1, l2 = (_indent(_line_of(lines, t)) for t in ("LvlZero", "LvlOne", "LvlTwo"))
    assert l0 < l1 < l2


def test_E2_table_as_markdown_rows(deck, tmp_path):
    src = build_rich_deck(tmp_path / "in.pptx", make_png(tmp_path / "p.png", 300, 200))
    s = parse_md(_extract(deck, tmp_path, src))[2]
    tbl_line = [v for v in s["shapes"].values() if v[1] == "Tbl"][0]
    assert "table" in tbl_line[2] and "2x3" in tbl_line[2]
    for r in range(2):
        pat = re.compile(r"\|\s*" + r"\s*\|\s*".join(f"c{r}{c}x" for c in range(3)) + r"\s*\|")
        assert any(pat.search(l) for l in s["lines"]), f"row {r} missing"


def test_E2_picture_chart_group_kinds(deck, tmp_path):
    src = build_rich_deck(tmp_path / "in.pptx", make_png(tmp_path / "p.png", 300, 200))
    md = parse_md(_extract(deck, tmp_path, src))
    pic = [v for v in md[3]["shapes"].values() if v[1] == "Pic"][0]
    assert "picture" in pic[2]
    chart = [v for v in md[4]["shapes"].values() if v[1] == "Chart"][0]
    assert "chart" in chart[2]
    shapes5 = md[5]["shapes"]
    grp = [v for v in shapes5.values() if v[1] == "Grp"][0]
    assert "group" in grp[2]
    children = [v for v in shapes5.values() if v[1] in ("ChildA", "ChildB")]
    assert len(children) == 2
    assert all(c[0] > grp[0] for c in children), "group children must be indented under the group"


def test_E3_notes_included_and_no_notes(deck, tmp_path):
    src = build_basic_deck(tmp_path / "in.pptx", n=3)
    text = _extract(deck, tmp_path, src)
    assert "Speaker notes 2" in text
    md2 = tmp_path / "nn.md"
    r = deck("extract", src, "-o", md2, "--no-notes")
    assert r.rc == 0, r
    assert "Speaker notes" not in md2.read_text(encoding="utf-8")


def test_E3_slides_filter(deck, tmp_path):
    src = build_basic_deck(tmp_path / "in.pptx", n=5)
    text = _extract(deck, tmp_path, src, "--slides", "2,4")
    assert sorted(parse_md(text)) == [2, 4]
    assert "title1word" not in text and "title3word" not in text and "title5word" not in text


def test_E4_json_matches_markdown(deck, tmp_path):
    src = build_rich_deck(tmp_path / "in.pptx", make_png(tmp_path / "p.png", 300, 200))
    md_path, js_path = tmp_path / "deck.md", tmp_path / "deck.json"
    r = deck("extract", src, "-o", md_path, "--json", js_path)
    assert r.rc == 0, r
    md = parse_md(md_path.read_text(encoding="utf-8"))
    data = json.loads(js_path.read_text(encoding="utf-8"))
    assert len(data["slides"]) == len(md)
    keys = {"id", "name", "kind", "x", "y", "w", "h", "font_pt", "text", "paragraphs", "children"}
    for n, js in enumerate(data["slides"], 1):
        md_top = {i: v for i, v in md[n]["shapes"].items()}
        top = js["shapes"]
        for sh in top:
            assert keys <= set(sh), f"missing keys {keys - set(sh)}"
        top_ids = {sh["id"] for sh in top}
        child_ids = {c["id"] for sh in top for c in (sh["children"] or [])}
        assert top_ids | child_ids == set(md_top), f"slide {n} ids differ"
        for sh in top:
            assert md_top[sh["id"]][1] == sh["name"]
            for line in (sh["text"] or "").splitlines():
                if line.strip():
                    assert line.strip() in "\n".join(md[n]["lines"])


def test_E5_markdown_is_compact(deck, tmp_path):
    src = build_basic_deck(tmp_path / "in.pptx", n=30, notes=False)
    with zipfile.ZipFile(src) as z:
        xml_bytes = sum(len(z.read(n)) for n in z.namelist()
                        if re.fullmatch(r"ppt/slides/slide\d+\.xml", n))
    text = _extract(deck, tmp_path, src)
    assert len(parse_md(text)) == 30
    md_bytes = len(text.encode("utf-8"))
    assert md_bytes <= 0.25 * xml_bytes, (md_bytes, xml_bytes)
