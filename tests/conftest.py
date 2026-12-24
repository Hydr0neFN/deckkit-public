"""Shared fixtures and deck builders for the deckkit acceptance tests (tests/test_acc_*.py).

Decks are built with python-pptx under tmp_path; images are generated with Pillow.
Tests only use the public interface: deckkit.<module>.main(argv), the files it writes,
stdout/stderr, and deckkit.animate.apply_plan.

Markers:
  heavy   - needs Microsoft PowerPoint; opt-in with DECKKIT_HEAVY=1 (never launched by default)
  soffice - needs LibreOffice soffice (skipped when missing)
"""
import hashlib
import importlib
import json
import os
import posixpath
import shutil
import subprocess
import sys
import zipfile
from collections import Counter
from pathlib import Path

import pytest
import yaml
from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.text import MSO_AUTO_SIZE
from pptx.util import Inches, Pt

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "pr": "http://schemas.openxmlformats.org/package/2006/relationships",
}

EMU_IN = 914400
LAYOUT_TITLE_CONTENT = 1
LAYOUT_TITLE_ONLY = 5
LAYOUT_BLANK = 6


# --------------------------------------------------------------------------- markers / skips

def _find_soffice():
    for cand in (shutil.which("soffice"), "/opt/homebrew/bin/soffice",
                 "/Applications/LibreOffice.app/Contents/MacOS/soffice",
                 r"C:\Program Files\LibreOffice\program\soffice.exe"):
        if cand and Path(cand).exists():
            return cand
    return None


def _powerpoint_present():
    if sys.platform == "darwin":
        return Path("/Applications/Microsoft PowerPoint.app").exists()
    if sys.platform.startswith("win"):
        for base in (os.environ.get("ProgramFiles", ""), os.environ.get("ProgramFiles(x86)", "")):
            if base and list(Path(base).glob("Microsoft Office/root/Office*/POWERPNT.EXE")):
                return True
    return False


SOFFICE = _find_soffice()
HEAVY_OK = _powerpoint_present() and os.environ.get("DECKKIT_HEAVY") == "1"


def pytest_configure(config):
    config.addinivalue_line("markers", "heavy: needs Microsoft PowerPoint; opt-in via DECKKIT_HEAVY=1")
    config.addinivalue_line("markers", "soffice: needs LibreOffice soffice")


def pytest_collection_modifyitems(config, items):
    skip_heavy = pytest.mark.skip(reason="PowerPoint absent or DECKKIT_HEAVY!=1")
    skip_soffice = pytest.mark.skip(reason="soffice not found")
    for item in items:
        if "heavy" in item.keywords and not HEAVY_OK:
            item.add_marker(skip_heavy)
        if "soffice" in item.keywords and not SOFFICE:
            item.add_marker(skip_soffice)


# --------------------------------------------------------------------------- running commands

class Result:
    def __init__(self, rc, out, err):
        self.rc, self.out, self.err = rc, out, err

    def __repr__(self):
        return f"Result(rc={self.rc!r}, out={self.out[-800:]!r}, err={self.err[-800:]!r})"


def _exit_code(e):
    if e.code is None:
        return 0
    return e.code if isinstance(e.code, int) else 1


@pytest.fixture
def deck(capsys):
    """deck("extract", in_path, "-o", out) -> Result; calls deckkit.<module>.main(argv)."""
    def _run(module, *argv):
        mod = importlib.import_module(f"deckkit.{module}")
        capsys.readouterr()
        try:
            rc = mod.main([str(a) for a in argv])
        except SystemExit as e:
            rc = _exit_code(e)
        out, err = capsys.readouterr()
        return Result(rc, out, err)
    return _run


# --------------------------------------------------------------------------- file helpers

def md5_file(path):
    return hashlib.md5(Path(path).read_bytes()).hexdigest()


def snapshot(root):
    """{relative path: md5} of every file under root."""
    root = Path(root)
    return {str(p.relative_to(root)): md5_file(p) for p in sorted(root.rglob("*")) if p.is_file()}


def members(path):
    with zipfile.ZipFile(path) as z:
        return {n: z.read(n) for n in z.namelist()}


def slide_xml(path, n):
    """Bytes of the slide part that is slide n (1-based, presentation order)."""
    return members(path)[slide_partname(path, n)]


def slide_partname(path, n):
    prs = Presentation(str(path))
    return prs.slides[n - 1].part.partname.lstrip("/")


def check_package(path):
    """G4: opens with python-pptx, testzip clean, no duplicate members, every internal rel resolves."""
    Presentation(str(path))
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        assert z.testzip() is None, f"corrupt member in {path}"
        dups = [n for n, c in Counter(names).items() if c > 1]
        assert not dups, f"duplicate zip members: {dups}"
        nameset = set(names)
        for rels in [n for n in names if n.endswith(".rels")]:
            src_dir = posixpath.dirname(posixpath.dirname(rels))  # strip "_rels/"
            root = etree.fromstring(z.read(rels))
            for rel in root.findall("pr:Relationship", NS):
                if rel.get("TargetMode") == "External":
                    continue
                tgt = rel.get("Target")
                if tgt.startswith("/"):
                    full = tgt.lstrip("/")
                else:
                    full = posixpath.normpath(posixpath.join(src_dir, tgt))
                assert full in nameset, f"{rels}: rel {rel.get('Id')} -> missing {full}"


def write_spec(path, ops):
    """Spec form chosen for the tests: {ops: [{op: <name>, ...fields}]}."""
    Path(path).write_text(yaml.safe_dump({"ops": ops}, sort_keys=False, allow_unicode=True))
    return Path(path)


def write_yaml(path, data):
    Path(path).write_text(yaml.safe_dump(data, sort_keys=False, allow_unicode=True))
    return Path(path)


def make_png(path, w, h, color=(200, 30, 30)):
    Image.new("RGB", (w, h), color).save(path, format="PNG")
    return Path(path)


def shape_by_name(slide, name):
    for sh in slide.shapes:
        if sh.name == name:
            return sh
    raise KeyError(name)


def find_json(text):
    """Parse stdout that should be JSON (tolerates trailing non-JSON lines)."""
    text = text.strip()
    try:
        return json.loads(text)
    except ValueError:
        pass
    for i, ch in enumerate(text):
        if ch in "[{":
            try:
                obj, _ = json.JSONDecoder().raw_decode(text[i:])
                return obj
            except ValueError:
                continue
    raise AssertionError(f"no JSON in output: {text[:400]!r}")


# --------------------------------------------------------------------------- deck builders

def new_prs(wide=False):
    prs = Presentation()
    if wide:
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)
    return prs


def set_title(slide, text, size=None):
    slide.shapes.title.text = text
    if size:
        for r in slide.shapes.title.text_frame.paragraphs[0].runs:
            r.font.size = Pt(size)
    return slide.shapes.title


def add_textbox(slide, x, y, w, h, paragraphs, size=18, font=None, name=None, wrap=True,
                autofit_off=False):
    """paragraphs: list of str or (text, level)."""
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = wrap
    if autofit_off:
        tf.auto_size = MSO_AUTO_SIZE.NONE
    for i, item in enumerate(paragraphs):
        text, level = (item, 0) if isinstance(item, str) else item
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.level = level
        r = p.add_run()
        r.text = text
        if size:
            r.font.size = Pt(size)
        if font:
            r.font.name = font
    if name:
        tb.name = name
    return tb


def set_notes(slide, text):
    slide.notes_slide.notes_text_frame.text = text


def add_basic_slide(prs, k, notes=True, body=True):
    s = prs.slides.add_slide(prs.slide_layouts[LAYOUT_TITLE_ONLY])
    set_title(s, f"Slide {k} title{k}word", size=32)
    if body:
        add_textbox(s, 0.5, 1.8, 6.0, 3.0,
                    [f"Body {k} point one", (f"Body {k} sub point", 1)], name=f"Body {k}")
    if notes:
        set_notes(s, f"Speaker notes {k}")
    return s


def build_basic_deck(path, n=3, notes=True, wide=False):
    """n slides: Title Only layout, title 'Slide k title{k}word', textbox 'Body k' (18pt)."""
    prs = new_prs(wide)
    for k in range(1, n + 1):
        add_basic_slide(prs, k, notes=notes)
    prs.save(str(path))
    return Path(path)


def build_picture_deck(path, png, n=3, pic_slide=2, wide=False):
    """build_basic_deck + a picture named 'Pic' on pic_slide at (7.0,1.8) 2.0in wide."""
    prs = new_prs(wide)
    for k in range(1, n + 1):
        s = add_basic_slide(prs, k)
        if k == pic_slide:
            pic = s.shapes.add_picture(str(png), Inches(7.0), Inches(1.8), width=Inches(2.0))
            pic.name = "Pic"
    prs.save(str(path))
    return Path(path)


def build_rich_deck(path, png):
    """One slide each: bullets, table, picture, chart, group (for extract)."""
    prs = new_prs()
    s1 = prs.slides.add_slide(prs.slide_layouts[LAYOUT_TITLE_ONLY])
    set_title(s1, "Bullets slide")
    add_textbox(s1, 0.5, 1.8, 6, 3, [("LvlZero item", 0), ("LvlOne item", 1), ("LvlTwo item", 2)],
                name="Bullets")
    s2 = prs.slides.add_slide(prs.slide_layouts[LAYOUT_TITLE_ONLY])
    set_title(s2, "Table slide")
    tbl = s2.shapes.add_table(2, 3, Inches(0.5), Inches(1.8), Inches(6), Inches(1.0))
    tbl.name = "Tbl"
    for r in range(2):
        for c in range(3):
            tbl.table.cell(r, c).text = f"c{r}{c}x"
    s3 = prs.slides.add_slide(prs.slide_layouts[LAYOUT_TITLE_ONLY])
    set_title(s3, "Picture slide")
    pic = s3.shapes.add_picture(str(png), Inches(1), Inches(2), width=Inches(3))
    pic.name = "Pic"
    s4 = prs.slides.add_slide(prs.slide_layouts[LAYOUT_TITLE_ONLY])
    set_title(s4, "Chart slide")
    cd = CategoryChartData()
    cd.categories = ["a", "b"]
    cd.add_series("s", (1, 2))
    ch = s4.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1), Inches(2), Inches(4),
                             Inches(3), cd)
    ch.name = "Chart"
    s5 = prs.slides.add_slide(prs.slide_layouts[LAYOUT_TITLE_ONLY])
    set_title(s5, "Group slide")
    grp = s5.shapes.add_group_shape()
    grp.name = "Grp"
    a = grp.shapes.add_textbox(Inches(1), Inches(2), Inches(2), Inches(1))
    a.text_frame.text = "GroupChildA"
    a.name = "ChildA"
    b = grp.shapes.add_textbox(Inches(4), Inches(2), Inches(2), Inches(1))
    b.text_frame.text = "GroupChildB"
    b.name = "ChildB"
    prs.save(str(path))
    return Path(path)


def add_pagenum_box(slide, text, x=9.0, y=7.0, name=None):
    return add_textbox(slide, x, y, 0.6, 0.35, [text], size=12, name=name)


def inject_xml(slide, xml, after_tag="clrMapOvr"):
    """Insert a p:sld child (e.g. p:transition / p:timing) right after cSld/clrMapOvr."""
    el = etree.fromstring(
        f'<root xmlns:p="{NS["p"]}" xmlns:a="{NS["a"]}">{xml}</root>')[0]
    sld = slide._element
    anchor = sld.find(f"p:{after_tag}", NS)
    if anchor is None:
        anchor = sld.find("p:cSld", NS)
    anchor.addnext(el)
    return el


def soffice_pdf(pptx, outdir):
    """Convert with LibreOffice using a private profile; returns the PDF path."""
    outdir = Path(outdir)
    outdir.mkdir(parents=True, exist_ok=True)
    profile = (outdir / "lo_profile").resolve().as_uri()
    subprocess.run([SOFFICE, f"-env:UserInstallation={profile}", "--headless", "--convert-to",
                    "pdf", "--outdir", str(outdir), str(pptx)],
                   check=True, capture_output=True, timeout=300)
    pdf = outdir / (Path(pptx).stem + ".pdf")
    assert pdf.exists(), "soffice produced no PDF (fixture problem)"
    return pdf


def timing_spids(xml_bytes):
    root = etree.fromstring(xml_bytes)
    return [el.get("spid") for el in root.iter(f"{{{NS['p']}}}spTgt")]


def ctn_ids(xml_bytes):
    root = etree.fromstring(xml_bytes)
    return [el.get("id") for el in root.iter(f"{{{NS['p']}}}cTn")]


def cnvpr_ids(xml_bytes):
    root = etree.fromstring(xml_bytes)
    return [el.get("id") for el in root.iter(f"{{{NS['p']}}}cNvPr")]
