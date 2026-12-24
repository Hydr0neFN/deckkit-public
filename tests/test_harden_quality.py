"""Hardening: quality on real decks and text H13-H16 (ACCEPTANCE.md).

Real decks come from env DECKKIT_W38 / DECKKIT_W43 (tests skip when unset). H13 ground truth
lives in tests/data/lint_truth_{w38,w43}.json and is tied to the deck md5 it was labelled on.
"""
import json
import os
import random
import re
import zipfile
from pathlib import Path

import pytest
from lxml import etree
from PIL import Image, ImageChops
from pptx import Presentation

from conftest import (EMU_IN, LAYOUT_TITLE_ONLY, NS, add_textbox,
                      build_basic_deck, check_package, find_json, md5_file, new_prs, set_notes,
                      set_title, shape_by_name, write_spec)
from test_harden_common import assert_clean_exit
from test_harden_common import cli  # noqa: F401 - pytest fixture

DATA = Path(__file__).resolve().parent / "data"
A_R = f"{{{NS['a']}}}r"
A_T = f"{{{NS['a']}}}t"
A_RPR = f"{{{NS['a']}}}rPr"


def real_deck(var):
    path = os.environ.get(var)
    if not path:
        pytest.skip(f"{var} not set")
    p = Path(path)
    assert p.is_file(), f"{var}={p} does not exist"
    return p


# --------------------------------------------------------------------------- H13 lint ground truth

def _truth(name, deck):
    path = DATA / f"lint_truth_{name}.json"
    if not path.is_file():
        pytest.skip(f"{path.name} is not in the repo (it describes a private deck)")
    truth = json.loads(path.read_text())
    assert md5_file(deck) == truth["md5"], (
        f"{deck} (md5 {md5_file(deck)}) is not the deck the ground truth was labelled on "
        f"({truth['md5']}); relabel tests/data/lint_truth_{name}.json")
    return {(f["rule"], f["slide"], f["shape_id"]): f for f in truth["findings"]}


def _lint_findings(cli, deck, *extra):
    r = cli("lint", deck, "--json", *extra)
    assert_clean_exit(r, allowed=(0, 1))
    data = find_json(r.out)
    return data


@pytest.mark.parametrize("name,var", [("w38", "DECKKIT_W38"), ("w43", "DECKKIT_W43")])
def test_H13_findings_match_ground_truth_no_fp(cli, name, var):
    """H13: every non-small-font lint finding is in the ground truth, and none is a false positive."""
    deck = real_deck(var)
    truth = _truth(name, deck)
    findings = [f for f in _lint_findings(cli, deck) if f["rule"] != "small-font"]
    unknown = [f for f in findings if (f["rule"], f["slide"], f["shape_id"]) not in truth]
    fps = [(f, truth[(f["rule"], f["slide"], f["shape_id"])]["note"]) for f in findings
           if (f["rule"], f["slide"], f["shape_id"]) in truth
           and truth[(f["rule"], f["slide"], f["shape_id"])]["verdict"] == "FP"]
    assert not unknown, f"findings without a ground-truth verdict (label them): {unknown}"
    assert not fps, f"false positives: {fps}"


@pytest.fixture(scope="module")
def rendered(tmp_path_factory):
    """Lazily soffice-render a real deck once per module: deck path -> png dir."""
    cache = {}

    def get(cli_run, deck):
        if deck not in cache:
            out = tmp_path_factory.mktemp("h13_render")
            r = cli_run("render", deck, "-o", out, "--engine", "soffice")
            assert r.rc == 0, r
            cache[deck] = out / "png"
        return cache[deck]
    return get


@pytest.mark.soffice
@pytest.mark.parametrize("var", ["DECKKIT_W38", "DECKKIT_W43"])
def test_H13_png_dir_flags_exactly_error_or_non_small_font_slides(cli, rendered, var):
    """H13: in --png-dir mode the flagged slides = slides with an error or a non-small-font warn.
    info findings (e.g. H21 no-alt-text) never flag a slide."""
    deck = real_deck(var)
    png_dir = rendered(cli, deck)
    data = _lint_findings(cli, deck, "--png-dir", png_dir)
    assert isinstance(data, dict), "--json --png-dir must print one JSON object"
    expected = {f["slide"] for f in data["findings"]
                if f["severity"] == "error"
                or (f["severity"] == "warn" and f["rule"] != "small-font")}
    flagged = {int(re.search(r"-(\d+)\.png$", p).group(1)) for p in data["flagged_pngs"]}
    assert flagged == expected


# --------------------------------------------------------------------------- H14 import layout mapping

def layout_source(path):
    """Slides: 1 on 'Title and Content' (name exists in dst), 2 on a layout renamed
    'TEST_MOCK Renamed' (type titleOnly), 3 on 'TEST_MOCK Odd' (type tbl: no such layout in dst).
    Every slide has a title and notes 'TEST_MOCK notes k'."""
    prs = new_prs()
    renamed = prs.slide_layouts[LAYOUT_TITLE_ONLY]
    renamed._element.cSld.set("name", "TEST_MOCK Renamed")
    odd = prs.slide_layouts[6]  # Blank
    odd._element.cSld.set("name", "TEST_MOCK Odd")
    odd._element.set("type", "tbl")
    for k, layout in enumerate([prs.slide_layouts[1], renamed, odd], start=1):
        s = prs.slides.add_slide(layout)
        if s.shapes.title is not None:
            s.shapes.title.text = f"TEST_MOCK src {k}"
        else:
            add_textbox(s, 0.5, 0.3, 8, 1, [f"TEST_MOCK src {k}"], size=32, name=f"Title box {k}")
        set_notes(s, f"TEST_MOCK notes {k}")
    prs.save(str(path))
    return Path(path)


def _parts(path, pattern):
    with zipfile.ZipFile(path) as z:
        return sorted(n for n in z.namelist() if re.fullmatch(pattern, n))


def _slide_by_text(path, text):
    for s in Presentation(str(path)).slides:
        if any(sh.has_text_frame and sh.text_frame.text == text for sh in s.shapes):
            return s
    raise AssertionError(f"no slide with {text!r}")


def _import(cli, tmp_path, slides):
    src = layout_source(tmp_path / "src.pptx")
    dst = build_basic_deck(tmp_path / "dst.pptx", n=2)
    out = tmp_path / "out.pptx"
    r = cli("apply", dst, write_spec(tmp_path / "spec.yaml", [
        {"op": "import", "from": str(src), "slides": slides, "at": 2}]), "-o", out)
    assert_clean_exit(r, allowed=(0,))
    check_package(out)
    return dst, out, r


def _layout_warnings(err, name):
    return [l for l in err.splitlines() if name in l]


def test_H14_exact_name_no_warning(cli, tmp_path):
    """H14: a layout with the same name in the destination is used (no fallback)."""
    dst, out, r = _import(cli, tmp_path, "1")
    s = _slide_by_text(out, "TEST_MOCK src 1")
    assert s.slide_layout.name == "Title and Content"
    assert not [l for l in r.err.splitlines() if "fallback" in l.lower()], r.err


def test_H14_same_type_fallback_one_warning(cli, tmp_path):
    """H14: no name match -> destination layout of the same type, one stderr warning."""
    dst, out, r = _import(cli, tmp_path, "2")
    s = _slide_by_text(out, "TEST_MOCK src 2")
    assert s.slide_layout.name == "Title Only"
    assert len(_layout_warnings(r.err, "TEST_MOCK Renamed")) == 1, r.err


def test_H14_first_layout_fallback_one_warning(cli, tmp_path):
    """H14: no name or type match -> the destination's first layout, one stderr warning."""
    dst, out, r = _import(cli, tmp_path, "3")
    s = _slide_by_text(out, "TEST_MOCK src 3")
    first = Presentation(str(dst)).slide_layouts[0].name
    assert s.slide_layout.name == first
    assert len(_layout_warnings(r.err, "TEST_MOCK Odd")) == 1, r.err


def test_H14_one_warning_per_fallback_notes_and_no_master_added(cli, tmp_path):
    """H14: importing all three: one warning per fallback (2), notes copied, layouts are the
    destination's own, no source slideMaster/theme part added."""
    dst, out, r = _import(cli, tmp_path, "1,2,3")
    assert len(_layout_warnings(r.err, "TEST_MOCK Renamed")) == 1, r.err
    assert len(_layout_warnings(r.err, "TEST_MOCK Odd")) == 1, r.err
    dst_layouts = {l.part.partname for l in Presentation(str(dst)).slide_layouts}
    for k in (1, 2, 3):
        s = _slide_by_text(out, f"TEST_MOCK src {k}")
        assert s.notes_slide.notes_text_frame.text == f"TEST_MOCK notes {k}"
        assert s.slide_layout.part.partname in dst_layouts
    for pat in (r"ppt/slideMasters/slideMaster\d+\.xml", r"ppt/theme/theme\d+\.xml",
                r"ppt/slideLayouts/slideLayout\d+\.xml"):
        assert _parts(out, pat) == _parts(dst, pat), pat


# --------------------------------------------------------------------------- H15 rPr preserved (W43)

def run_attrs(path):
    """{(slide no, xpath of a:r): (text, rPr attributes)} over all slides."""
    out = {}
    with zipfile.ZipFile(path) as z:
        prs = Presentation(str(path))
        for n, s in enumerate(prs.slides, start=1):
            root = etree.fromstring(z.read(s.part.partname.lstrip("/")))
            tree = root.getroottree()
            for r in root.iter(A_R):
                rpr = r.find(A_RPR)
                t = r.find(A_T)
                out[(n, tree.getpath(r))] = ((t.text or "") if t is not None else "",
                                            dict(rpr.attrib) if rpr is not None else {})
    return out


def _para_runs(p):
    return [r for r in p if r.tag == A_R]


def pick_replace_target(path):
    """A word (>= 7 letters) occurring once in all slide text, inside one run of a paragraph that
    has other runs. Returns (slide no, word)."""
    prs = Presentation(str(path))
    paras = []
    for n, s in enumerate(prs.slides, start=1):
        for p in s.shapes._spTree.iter(f"{{{NS['a']}}}p"):
            paras.append((n, p, "".join(t.text or "" for t in p.iter(A_T))))
    alltext = "\n".join(t for _, _, t in paras)
    for n, p, _ in paras:
        runs = _para_runs(p)
        if len(runs) < 2:
            continue
        for r in runs:
            for w in re.findall(r"[A-Za-z]{7,}", "".join(t.text or "" for t in r.iter(A_T))):
                if alltext.count(w) == 1 and w[::-1] != w:
                    return n, w
    pytest.skip("no suitable unique word in a multi-run paragraph")


def pick_set_text_target(path):
    """A top-level non-placeholder text box on a slide with other text-bearing shapes."""
    prs = Presentation(str(path))
    for n, s in enumerate(prs.slides, start=1):
        texty = [sh for sh in s.shapes if sh.has_text_frame and sh.text_frame.text.strip()]
        if len(texty) < 3:
            continue
        for sh in texty:
            if not sh.is_placeholder and len(sh.text_frame.text) >= 10:
                return n, sh
    pytest.skip("no suitable set_text target")


def test_H15_replace_keeps_every_rpr_attribute(cli, tmp_path):
    """H15: replace on W43: every run keeps all its a:rPr attributes (only the needle text changes)."""
    deck = real_deck("DECKKIT_W43")
    n, word = pick_replace_target(deck)
    out = tmp_path / "out.pptx"
    r = cli("apply", deck, write_spec(tmp_path / "spec.yaml", [
        {"op": "replace", "find": word, "replace": word[::-1], "slides": [n]}]), "-o", out)
    assert_clean_exit(r, allowed=(0,))
    before, after = run_attrs(deck), run_attrs(out)
    assert before.keys() == after.keys(), "run structure changed"
    changed = [k for k in before if before[k][1] != after[k][1]]
    assert not changed, [(k, before[k][1], after[k][1]) for k in changed[:5]]
    texts = [k for k in before if before[k][0] != after[k][0]]
    assert len(texts) == 1 and word[::-1] in after[texts[0]][0]


def test_H15_set_text_keeps_untouched_runs_rpr(cli, tmp_path):
    """H15: set_text on a W43 shape: runs outside the target shape keep every a:rPr attribute."""
    deck = real_deck("DECKKIT_W43")
    n, sh = pick_set_text_target(deck)
    paras = [p.text.replace("\v", " ")[::-1] for p in sh.text_frame.paragraphs]
    out = tmp_path / "out.pptx"
    r = cli("apply", deck, write_spec(tmp_path / "spec.yaml", [
        {"op": "set_text", "slide": n, "shape": sh.shape_id, "paragraphs": paras}]), "-o", out)
    assert_clean_exit(r, allowed=(0,))
    with zipfile.ZipFile(deck) as z:
        root = etree.fromstring(z.read(sh.part.partname.lstrip("/")))
    target_path = next(root.getroottree().getpath(e.getparent().getparent())
                       for e in root.iter(f"{{{NS['p']}}}cNvPr") if e.get("id") == str(sh.shape_id))
    before, after = run_attrs(deck), run_attrs(out)
    untouched = [k for k in before if not (k[0] == n and k[1].startswith(target_path + "/"))]
    assert untouched
    lost = [k for k in untouched if k not in after or after[k] != before[k]]
    assert not lost, [(k, before[k], after.get(k)) for k in lost[:5]]


def _png_of(outdir):
    pngs = sorted((outdir / "png").glob("*.png"))
    assert len(pngs) == 1, pngs
    return pngs[0]


@pytest.mark.heavy
@pytest.mark.parametrize("op", ["replace", "set_text"])
def test_H15_render_diff_only_inside_target_bbox(cli, tmp_path, op):
    """H15 [heavy]: PowerPoint render at 150 dpi: no pixel outside the target bbox + 4 px changes by
    more than 32 in any channel."""
    deck = real_deck("DECKKIT_W43")
    if op == "replace":
        n, word = pick_replace_target(deck)
        spec = [{"op": "replace", "find": word, "replace": word[::-1], "slides": [n]}]
        s = Presentation(str(deck)).slides[n - 1]
        sh = next(x for x in s.shapes if x.has_text_frame and word in x.text_frame.text)
    else:
        n, sh = pick_set_text_target(deck)
        spec = [{"op": "set_text", "slide": n, "shape": sh.shape_id,
                 "paragraphs": [p.text.replace("\v", " ")[::-1]
                                for p in sh.text_frame.paragraphs]}]
    out = tmp_path / "out.pptx"
    r = cli("apply", deck, write_spec(tmp_path / "spec.yaml", spec), "-o", out)
    assert_clean_exit(r, allowed=(0,))
    imgs = []
    for name, src in (("before", deck), ("after", out)):
        rr = cli("render", src, "-o", tmp_path / name, "--engine", "powerpoint", "--dpi", "150",
                 "--slides", str(n))
        assert rr.rc == 0, rr
        imgs.append(Image.open(_png_of(tmp_path / name)).convert("RGB"))
    a, b = imgs
    assert a.size == b.size
    px = 150 / EMU_IN
    x0, y0 = int(sh.left * px) - 4, int(sh.top * px) - 4
    x1, y1 = int((sh.left + sh.width) * px) + 4, int((sh.top + sh.height) * px) + 4
    diff = ImageChops.difference(a, b)
    mask = Image.merge("RGB", [c.point(lambda v: 255 if v > 32 else 0) for c in diff.split()])
    mask = mask.convert("L").point(lambda v: 255 if v else 0)
    mask.paste(0, (max(x0, 0), max(y0, 0), min(x1, a.width), min(y1, a.height)))
    assert mask.getbbox() is None, f"pixels changed outside the target bbox: {mask.getbbox()}"


# --------------------------------------------------------------------------- H16 CJK / RTL round trip

CJK = "日本語のテキスト・中文简体與繁體・한국어 텍스트"
RTL = "שלום עולם · مرحبا بالعالم"
MIXED = "Mix 中文 עברית ‏RLM‏ é 가 𝄞🙂 ＡＢＣ１２３"
SAMPLES = {"cjk": CJK, "rtl": RTL, "mixed": MIXED}


def _a_t_texts(path, n):
    with zipfile.ZipFile(path) as z:
        part = Presentation(str(path)).slides[n - 1].part.partname.lstrip("/")
        root = etree.fromstring(z.read(part))
    return ["".join(t.text or "" for t in p.iter(A_T)) for p in root.iter(f"{{{NS['a']}}}p")]


@pytest.mark.parametrize("key", sorted(SAMPLES))
def test_H16_set_text_round_trips(cli, tmp_path, key):
    """H16: set_text with CJK/RTL text stores exactly those code points (UTF-8 byte-equal)."""
    text = SAMPLES[key]
    src = build_basic_deck(tmp_path / "in.pptx", n=2)
    out = tmp_path / "out.pptx"
    r = cli("apply", src, write_spec(tmp_path / "s.yaml", [
        {"op": "set_text", "slide": 2, "shape": "Body 2", "text": text},
        {"op": "set_text", "slide": 2, "shape": "title", "text": text}]), "-o", out)
    assert_clean_exit(r, allowed=(0,))
    s = Presentation(str(out)).slides[1]
    assert s.shapes.title.text_frame.text.encode("utf-8") == text.encode("utf-8")
    assert shape_by_name(s, "Body 2").text_frame.text.encode("utf-8") == text.encode("utf-8")


@pytest.mark.parametrize("key", sorted(SAMPLES))
def test_H16_replace_round_trips(cli, tmp_path, key):
    """H16: replace into and out of CJK/RTL text keeps the code points byte-equal."""
    text = SAMPLES[key]
    src = build_basic_deck(tmp_path / "in.pptx", n=2)
    mid = tmp_path / "mid.pptx"
    r = cli("apply", src, write_spec(tmp_path / "s1.yaml", [
        {"op": "replace", "find": "Body 2 point one", "replace": text}]), "-o", mid)
    assert_clean_exit(r, allowed=(0,))
    assert text in _a_t_texts(mid, 2)
    out = tmp_path / "out.pptx"
    r = cli("apply", mid, write_spec(tmp_path / "s2.yaml", [
        {"op": "replace", "find": text, "replace": f"«{text}»"}]), "-o", out)
    assert_clean_exit(r, allowed=(0,))
    got = [t for t in _a_t_texts(out, 2) if text in t]
    assert [g.encode("utf-8") for g in got] == [f"«{text}»".encode("utf-8")]


def _intl_deck(path, texts):
    prs = new_prs()
    for i, t in enumerate(texts, start=1):
        s = prs.slides.add_slide(prs.slide_layouts[LAYOUT_TITLE_ONLY])
        set_title(s, t)
        add_textbox(s, 0.5, 1.8, 8, 3, [t, (t, 1)], name=f"Intl {i}")
        set_notes(s, t)
    prs.save(str(path))
    return Path(path)


@pytest.mark.parametrize("key", sorted(SAMPLES))
def test_H16_extract_round_trips(cli, tmp_path, key):
    """H16: extract Markdown and JSON carry CJK/RTL text byte-equal (title, body, notes)."""
    text = SAMPLES[key]
    src = _intl_deck(tmp_path / "in.pptx", [text])
    md, js = tmp_path / "deck.md", tmp_path / "deck.json"
    r = cli("extract", src, "-o", md, "--json", js)
    assert_clean_exit(r, allowed=(0,))
    assert md.read_bytes().count(text.encode("utf-8")) >= 3  # title, body, notes
    blob = json.dumps(json.loads(js.read_text(encoding="utf-8")), ensure_ascii=False)
    assert text in blob


def _random_intl(rng):
    blocks = [(0x4E00, 0x9FFF), (0xAC00, 0xD7A3), (0x3040, 0x30FF), (0x05D0, 0x05EA),
              (0x0627, 0x064A), (0x0905, 0x0939), (0x1F600, 0x1F64F), (0xFF21, 0xFF3A)]
    words = []
    for _ in range(rng.randint(1, 5)):
        lo, hi = rng.choice(blocks)
        words.append("".join(chr(rng.randint(lo, hi)) for _ in range(rng.randint(1, 8))))
    return " ".join(words)


def test_H16_seeded_random_scripts_round_trip_set_text_and_extract(cli, tmp_path):
    """H16 (property, seeded): 25 random CJK/Hangul/kana/Hebrew/Arabic/Devanagari/emoji strings
    survive set_text and then extract byte-equal."""
    rng = random.Random(20261021)
    texts = [_random_intl(rng) for _ in range(25)]
    src = build_basic_deck(tmp_path / "in.pptx", n=len(texts), notes=False)
    out = tmp_path / "out.pptx"
    ops = [{"op": "set_text", "slide": i, "shape": f"Body {i}", "text": t}
           for i, t in enumerate(texts, start=1)]
    r = cli("apply", src, write_spec(tmp_path / "s.yaml", ops), "-o", out)
    assert_clean_exit(r, allowed=(0,))
    prs = Presentation(str(out))
    bad = [(i, t) for i, t in enumerate(texts, start=1)
           if shape_by_name(prs.slides[i - 1], f"Body {i}").text_frame.text != t]
    assert not bad, bad[:3]
    md = tmp_path / "deck.md"
    r = cli("extract", out, "-o", md)
    assert_clean_exit(r, allowed=(0,))
    raw = md.read_bytes()
    missing = [t for t in texts if t.encode("utf-8") not in raw]
    assert not missing, missing[:3]
