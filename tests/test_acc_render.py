"""Acceptance: render (R1-R6)."""
import shutil
import subprocess
from pathlib import Path

import fitz
import pytest
from PIL import Image

from conftest import build_basic_deck, md5_file

REPO = Path(__file__).resolve().parents[1]


def render(deck, src, outdir, *extra):
    r = deck("render", src, "-o", outdir, "--engine", "soffice", *extra)
    assert r.rc == 0, r
    return r


def pdf_pages(path):
    with fitz.open(str(path)) as d:
        return [p.get_text() for p in d]


@pytest.mark.soffice
def test_R1_soffice_pdf_and_pngs(deck, tmp_path):
    src = build_basic_deck(tmp_path / "talk.pptx", n=3)
    out = tmp_path / "out"
    r = render(deck, src, out)
    pdf = out / "talk.pdf"
    assert len(pdf_pages(pdf)) == 3
    pngs = sorted(p.name for p in (out / "png").glob("*.png"))
    assert pngs == ["talk-01.png", "talk-02.png", "talk-03.png"]
    printed = {Path(l.strip()).name for l in r.out.splitlines() if l.strip()}
    assert "talk.pdf" in printed and "talk-01.png" in printed


@pytest.mark.soffice
def test_R2_slides_subset_from_copy(deck, tmp_path):
    src = build_basic_deck(tmp_path / "talk.pptx", n=4)
    before = md5_file(src)
    out = tmp_path / "out"
    render(deck, src, out, "--slides", "2,3")
    pages = pdf_pages(out / "talk.pdf")
    assert len(pages) == 2
    assert "title2word" in pages[0] and "title3word" in pages[1]
    assert md5_file(src) == before


@pytest.mark.soffice
@pytest.mark.parametrize("n,sheets", [(12, ["sheet.png"]), (13, ["sheet-2.png", "sheet.png"])])
def test_R3_contact_sheets(deck, tmp_path, n, sheets):
    src = build_basic_deck(tmp_path / "talk.pptx", n=n, notes=False)
    out = tmp_path / "out"
    render(deck, src, out, "--sheet")
    assert sorted(p.name for p in out.glob("sheet*.png")) == sheets
    for s in sheets:
        with Image.open(out / s) as im:
            assert im.width > 0 and im.height > 0


@pytest.mark.soffice
def test_R4_crop_aspect(deck, tmp_path):
    src = build_basic_deck(tmp_path / "talk.pptx", n=3)
    out = tmp_path / "out"
    r = render(deck, src, out, "--crop", "2:1,1,5,3")
    pages_dir = (out / "png").resolve()
    crops = [Path(l.strip()) for l in r.out.splitlines() if l.strip().endswith(".png")]
    crops = [p if p.is_absolute() else (Path.cwd() / p) for p in crops]
    crops = [p for p in crops if p.resolve().parent != pages_dir and not p.name.startswith("sheet")]
    assert len(crops) == 1, r.out
    with Image.open(crops[0]) as im:
        assert abs(im.width / im.height - 2.0) <= 0.02, im.size


def _osascript(script):
    return subprocess.run(["osascript", "-e", script], capture_output=True, text=True,
                          timeout=300)


@pytest.mark.heavy
def test_R5_powerpoint_leaves_other_presentation(deck, tmp_path):
    if shutil.which("osascript") is None:
        pytest.skip("mac-only check")
    started_here = not subprocess.run(["pgrep", "-x", "Microsoft PowerPoint"],
                                      capture_output=True).stdout.strip()
    other = build_basic_deck(tmp_path / "TEST_MOCK_other.pptx", n=1)
    other_md5 = md5_file(other)
    _osascript(f'tell application "Microsoft PowerPoint" to open POSIX file "{other}"')
    try:
        src = build_basic_deck(tmp_path / "TEST_MOCK_render.pptx", n=2)
        r = deck("render", src, "-o", tmp_path / "out", "--engine", "powerpoint")
        assert r.rc == 0, r
        assert len(pdf_pages(tmp_path / "out" / "TEST_MOCK_render.pdf")) == 2
        names = _osascript('tell application "Microsoft PowerPoint" to get name of every '
                           'presentation').stdout
        assert "TEST_MOCK_other.pptx" in names
        assert md5_file(other) == other_md5
    finally:
        _osascript('tell application "Microsoft PowerPoint" to close (every presentation whose '
                   'name is "TEST_MOCK_other.pptx") saving no')
        if started_here:  # D9/D16: quit the PowerPoint this test started
            _osascript('tell application "Microsoft PowerPoint" to quit saving no')


def test_R6_windows_script_exists_and_parses():
    ps1 = REPO / "deckkit" / "scripts" / "ppt_export_win.ps1"
    assert ps1.is_file(), f"missing {ps1}"
    pwsh = shutil.which("pwsh") or shutil.which("powershell")
    if pwsh is None:
        pytest.skip("pwsh not installed: parse check not run (not_verified)")
    cmd = ("$e=$null; [void][System.Management.Automation.Language.Parser]::ParseFile("
           f"'{ps1}', [ref]$null, [ref]$e); if ($e.Count) {{ $e | Out-String; exit 1 }}")
    p = subprocess.run([pwsh, "-NoProfile", "-NonInteractive", "-Command", cmd],
                       capture_output=True, text=True, timeout=120)
    assert p.returncode == 0, p.stdout + p.stderr
