"""Hardening: render / PowerPoint lifecycle H9-H12 (.handoffs/HARDEN-draft.md).

Unit-lane safety: H9/H10 run `--engine auto|powerpoint`, which could start PowerPoint. When
PowerPoint is installed and DECKKIT_HEAVY!=1 they run the CLI under a guard instead:
  * macOS sandbox-exec profile denying exec of /usr/bin/osascript, /usr/bin/open and anything in
    PowerPoint.app, and denying Apple events;
  * fake `osascript` / `open` first on PATH that only record their argv to a marker file.
A marker file therefore means deckkit tried to drive PowerPoint (through PATH). Elsewhere with
PowerPoint installed (Windows) the tests skip unless heavy is granted.

H11/H12 are [heavy]: they drive the real PowerPoint and skip without DECKKIT_HEAVY=1.
Assumed interface (not in the checklist): env DECKKIT_PPT_TIMEOUT (seconds) overrides the 60 s
PowerPoint export timeout; DECKKIT_PPT_DIR (DESIGN.md) is the export folder.
"""
import os
import re
import subprocess
import sys
import time
import zipfile
from pathlib import Path

import fitz
import pytest

from conftest import _powerpoint_present, build_basic_deck, md5_file
from test_harden_common import (TRACEBACK, assert_clean_exit, cli_proc, dangling_rel_deck,
                                duplicate_member_deck, files_under, rewrite_zip)

ENGINE_LINE = re.compile(r"^engine: (powerpoint|soffice) \((.+)\)\s*$")
PPT_INSTALLED = _powerpoint_present()
SANDBOX = Path("/usr/bin/sandbox-exec")
GUARD_PROFILE = ('(version 1)(allow default)'
                 '(deny process-exec (literal "/usr/bin/osascript"))'
                 '(deny process-exec (literal "/usr/bin/open"))'
                 '(deny process-exec (subpath "/Applications/Microsoft PowerPoint.app"))'
                 '(deny appleevent-send)')


def _guard_available():
    if not PPT_INSTALLED:
        return True
    return sys.platform == "darwin" and SANDBOX.exists()


guarded = pytest.mark.skipif(not _guard_available(),
                             reason="PowerPoint installed and no sandbox guard on this OS")


class Guard:
    def __init__(self, tmp_path):
        self.fakebin = tmp_path / "TEST_MOCK_fakebin"
        self.marker = tmp_path / "TEST_MOCK_ppt_calls.txt"
        self.pptdir = tmp_path / "TEST_MOCK_pptdir"
        self.fakebin.mkdir()
        for name in ("osascript", "open"):
            f = self.fakebin / name
            f.write_text(f'#!/bin/sh\necho "{name} $*" >> "{self.marker}"\nexit 1\n')
            f.chmod(0o755)
        self.env = {"PATH": f"{self.fakebin}{os.pathsep}{os.environ.get('PATH', '')}",
                    "DECKKIT_PPT_DIR": str(self.pptdir)}
        self.wrap = (["/usr/bin/sandbox-exec", "-p", GUARD_PROFILE]
                     if PPT_INSTALLED and sys.platform == "darwin" else None)

    def run(self, *argv, timeout=600):
        r, _ = cli_proc(*argv, env=self.env, wrap=self.wrap, timeout=timeout)
        return r

    def ppt_calls(self):
        return self.marker.read_text() if self.marker.exists() else ""


def engine_lines(err):
    return [m for m in (ENGINE_LINE.match(l) for l in err.splitlines()) if m]


def pdf_pages(path):
    with fitz.open(str(path)) as d:
        return d.page_count


# --------------------------------------------------------------------------- H9

@guarded
@pytest.mark.soffice
def test_H9_auto_prints_engine_and_reason(tmp_path):
    """H9: render --engine auto prints `engine: <powerpoint|soffice> (<reason>)` on stderr."""
    g = Guard(tmp_path)
    src = build_basic_deck(tmp_path / "talk.pptx", n=2)
    out = tmp_path / "out"
    r = g.run("render", src, "-o", out, "--engine", "auto")
    assert_clean_exit(r, allowed=(0,))
    lines = engine_lines(r.err)
    assert lines, f"no `engine: <name> (<reason>)` line on stderr: {r.err[-1500:]!r}"
    assert lines[-1].group(2).strip()
    # PowerPoint is unavailable (absent or guarded), so the output came from soffice
    assert lines[-1].group(1) == "soffice", r.err
    assert pdf_pages(out / "talk.pdf") == 2


# --------------------------------------------------------------------------- H10

BAD_DECKS = {"dangling_rel": dangling_rel_deck, "duplicate_member": duplicate_member_deck}


@guarded
@pytest.mark.soffice
@pytest.mark.parametrize("defect", sorted(BAD_DECKS))
def test_H10_auto_sends_failing_deck_to_soffice(tmp_path, defect):
    """H10: a deck failing the package check goes to soffice under auto, never to PowerPoint."""
    g = Guard(tmp_path)
    bad = BAD_DECKS[defect](tmp_path / f"TEST_MOCK_{defect}.pptx", tmp_path)
    before = md5_file(bad)
    r = g.run("render", bad, "-o", tmp_path / "out", "--engine", "auto")
    assert_clean_exit(r, allowed=(0, 1))
    assert g.ppt_calls() == "", f"PowerPoint was driven: {g.ppt_calls()!r}"
    assert files_under(g.pptdir) == [], "deck was staged for PowerPoint"
    lines = engine_lines(r.err)
    assert lines and lines[-1].group(1) == "soffice", r.err[-1500:]
    assert md5_file(bad) == before


@guarded
@pytest.mark.parametrize("defect", sorted(BAD_DECKS))
def test_H10_powerpoint_engine_refuses_failing_deck(tmp_path, defect):
    """H10: with --engine powerpoint a deck failing the package check exits 1 and never reaches
    PowerPoint (no staging copy, no osascript/open)."""
    g = Guard(tmp_path)
    bad = BAD_DECKS[defect](tmp_path / f"TEST_MOCK_{defect}.pptx", tmp_path)
    out = tmp_path / "out"
    r = g.run("render", bad, "-o", out, "--engine", "powerpoint")
    assert_clean_exit(r, allowed=(1,))
    assert g.ppt_calls() == "", f"PowerPoint was driven: {g.ppt_calls()!r}"
    assert files_under(g.pptdir) == [], "deck was staged for PowerPoint"
    assert not list(out.rglob("*.pdf"))


# --------------------------------------------------------------------------- H11 / H12 [heavy]

mac_only = pytest.mark.skipif(sys.platform != "darwin", reason="mac PowerPoint lifecycle")
PPT_PROC = "Microsoft PowerPoint"


def _pids(name):
    p = subprocess.run(["pgrep", "-x", name], capture_output=True, text=True)
    return {int(x) for x in p.stdout.split()}


def _ppt_running():
    return bool(_pids(PPT_PROC))


def _osascript(script):
    return subprocess.run(["osascript", "-e", script], capture_output=True, text=True,
                          timeout=300)


def _open_presentations():
    if not _ppt_running():
        return []
    out = _osascript(f'tell application "{PPT_PROC}" to get name of every presentation').stdout
    return [n.strip() for n in out.split(",") if n.strip()]


def _wait(cond, secs=20):
    end = time.time() + secs
    while time.time() < end:
        if cond():
            return True
        time.sleep(0.5)
    return cond()


def repair_prompt_deck(path, tmp_path):
    """Passes the package check (G4) but PowerPoint shows a repair prompt.

    Corruption: a non-numeric <a:off x="..."> (ST_Coordinate). Verified by hand in real mac
    PowerPoint to open the repair dialog; the earlier unknown-element injection
    (<p:TEST_MOCK_bogus/>) is opened silently by current PowerPoint, so it made H11 vacuous (D15).
    """
    base = build_basic_deck(tmp_path / "rp_base.pptx", n=2)
    with zipfile.ZipFile(base) as z:
        xml = z.read("ppt/slides/slide1.xml")
    xml, n_sub = re.subn(rb'<a:off x="\d+"', b'<a:off x="TEST_MOCK_abc"', xml, count=1)
    assert n_sub == 1, "fixture: no <a:off x=...> found in slide1.xml"
    return rewrite_zip(base, path, replace={"ppt/slides/slide1.xml": xml})


@pytest.mark.heavy
@mac_only
@pytest.mark.parametrize("engine", ["powerpoint", "auto"])
def test_H11_timeout_or_dialog_closes_copy_and_falls_back(tmp_path, engine):
    """H11 [heavy]: on timeout/repair dialog render closes PowerPoint's copy, falls back to soffice
    (auto) or exits 1, and leaves no osascript/PowerPoint process it started."""
    timeout = 20
    src = repair_prompt_deck(tmp_path / "TEST_MOCK_repair.pptx", tmp_path)
    pptdir = tmp_path / "TEST_MOCK_pptdir"
    ppt_before = _ppt_running()
    osa_before = _pids("osascript")
    t0 = time.time()
    r, _ = cli_proc("render", src, "-o", tmp_path / "out", "--engine", engine,
                    env={"DECKKIT_PPT_TIMEOUT": str(timeout), "DECKKIT_PPT_DIR": str(pptdir)},
                    timeout=timeout + 600)
    elapsed = time.time() - t0
    try:
        assert TRACEBACK not in r.err, r.err[-2000:]
        assert elapsed < timeout + 180, f"render took {elapsed:.0f}s with a {timeout}s timeout"
        if engine == "powerpoint":
            assert r.rc == 1, r
        else:
            assert r.rc == 0, r
            assert pdf_pages(tmp_path / "out" / "TEST_MOCK_repair.pdf") == 2
            lines = engine_lines(r.err)
            assert lines and lines[-1].group(1) == "soffice", r.err[-1500:]
        assert _wait(lambda: not (_pids("osascript") - osa_before)), "osascript left running"
        if not ppt_before:
            assert _wait(lambda: not _ppt_running()), "PowerPoint started by render still runs"
        else:
            assert not [n for n in _open_presentations() if "TEST_MOCK_repair" in n]
        assert files_under(pptdir) == [], files_under(pptdir)
    finally:
        if _ppt_running():
            _osascript(f'tell application "{PPT_PROC}" to close (every presentation whose name '
                       f'contains "TEST_MOCK_repair") saving no')


@pytest.mark.heavy
@mac_only
def test_H12_powerpoint_not_running_before_not_running_after(tmp_path):
    """H12 [heavy]: PowerPoint not running before render -> not running after; export dir empty."""
    if _ppt_running():
        pytest.skip("PowerPoint is running; this branch needs it closed (not closing the user's)")
    src = build_basic_deck(tmp_path / "TEST_MOCK_render.pptx", n=2)
    pptdir = tmp_path / "TEST_MOCK_pptdir"
    r, _ = cli_proc("render", src, "-o", tmp_path / "out", "--engine", "powerpoint",
                    env={"DECKKIT_PPT_DIR": str(pptdir)}, timeout=900)
    assert r.rc == 0, r
    assert pdf_pages(tmp_path / "out" / "TEST_MOCK_render.pdf") == 2
    assert _wait(lambda: not _ppt_running()), "PowerPoint left running"
    assert files_under(pptdir) == [], f"leftovers (incl. ~$ lock files): {files_under(pptdir)}"


@pytest.mark.heavy
@mac_only
def test_H12_powerpoint_running_before_keeps_user_presentations(tmp_path):
    """H12 [heavy]: PowerPoint running with a user deck open -> it stays open and unmodified, the
    export copy is closed, PowerPoint keeps running, export dir empty."""
    started_here = not _ppt_running()
    other = build_basic_deck(tmp_path / "TEST_MOCK_user_open.pptx", n=1)
    other_md5 = md5_file(other)
    _osascript(f'tell application "{PPT_PROC}" to open POSIX file "{other}"')
    assert _wait(lambda: "TEST_MOCK_user_open.pptx" in _open_presentations(), 60), "fixture"
    try:
        src = build_basic_deck(tmp_path / "TEST_MOCK_render.pptx", n=2)
        pptdir = tmp_path / "TEST_MOCK_pptdir"
        r, _ = cli_proc("render", src, "-o", tmp_path / "out", "--engine", "powerpoint",
                        env={"DECKKIT_PPT_DIR": str(pptdir)}, timeout=900)
        assert r.rc == 0, r
        names = _open_presentations()
        assert "TEST_MOCK_user_open.pptx" in names, names
        assert not [n for n in names if "TEST_MOCK_render" in n], names
        assert _ppt_running()
        assert md5_file(other) == other_md5
        assert files_under(pptdir) == [], f"leftovers: {files_under(pptdir)}"
    finally:
        _osascript(f'tell application "{PPT_PROC}" to close (every presentation whose name is '
                   f'"TEST_MOCK_user_open.pptx") saving no')
        if started_here:
            _osascript(f'tell application "{PPT_PROC}" to quit')
