"""Shared helpers for the hardening tests (tests/test_harden_*.py, checklist ACCEPTANCE.md).

No tests live here. Everything goes through the public entry point deckkit.cli:main(argv)
(in-process via the `cli` fixture, or in a subprocess via cli_proc), the files it writes and
stdout/stderr. Unlike conftest's `deck` fixture, `cli` turns an uncaught exception into a
Result with rc="exception" and the traceback in err, so "no traceback" is a test failure
rather than a test error.
"""
import os
import random
import subprocess
import sys
import threading
import traceback
import warnings
import zipfile
from pathlib import Path

import pytest

from conftest import Result, _exit_code, build_basic_deck

TRACEBACK = "Traceback (most recent call last)"
EXC = "exception"
REPO = Path(__file__).resolve().parents[1]

# argv[1:] -> deckkit.cli.main, exit code = its return value (console-script semantics)
CLI_BOOT = "import sys; from deckkit.cli import main; sys.exit(main(sys.argv[1:]))"

RT_IMAGE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
RT_VIDEO = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/video"
RT_OLE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject"
RT_SLIDE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"
P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"
ASVG = "http://schemas.microsoft.com/office/drawing/2016/SVG/main"
SVG_EXT_URI = "{96DAC541-7B7A-43D3-8B79-37D633B846F1}"
SECTION_EXT_URI = "{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"


# --------------------------------------------------------------------------- running the CLI

@pytest.fixture
def cli(capsys):
    """cli("apply", in, spec, "-o", out) -> Result; deckkit.cli.main in-process, exceptions caught."""
    def _run(*argv):
        from deckkit.cli import main
        capsys.readouterr()
        tb = ""
        try:
            rc = main([str(a) for a in argv])
            rc = 0 if rc is None else rc
        except SystemExit as e:
            rc = _exit_code(e)
        except Exception:  # noqa: BLE001 - an uncaught exception is the failure being tested
            rc, tb = EXC, traceback.format_exc()
        out, err = capsys.readouterr()
        return Result(rc, out, err + tb)
    return _run


def cli_proc(*argv, env=None, timeout=300, cwd=None, wrap=None):
    """Run deckkit.cli.main(argv) in a fresh interpreter. Returns (Result, peak_rss_bytes).

    peak RSS comes from os.wait4 on the child itself (macOS reports bytes, Linux KiB).
    wrap: optional argv prefix (e.g. sandbox-exec ...). A timeout kills the child and yields
    rc="timeout".
    """
    cmd = list(wrap or []) + [sys.executable, "-c", CLI_BOOT] + [str(a) for a in argv]
    full_env = dict(os.environ)
    full_env.pop("DECKKIT_HEAVY", None)
    full_env.update(env or {})
    p = subprocess.Popen(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, env=full_env,
                         cwd=cwd)
    chunks = {"out": b"", "err": b""}

    def _drain(stream, key):
        chunks[key] = stream.read()

    threads = [threading.Thread(target=_drain, args=(p.stdout, "out")),
               threading.Thread(target=_drain, args=(p.stderr, "err"))]
    for t in threads:
        t.start()
    timed_out = []
    timer = threading.Timer(timeout, lambda: (timed_out.append(1), p.kill()))
    timer.start()
    try:
        _, status, usage = os.wait4(p.pid, 0)
    finally:
        timer.cancel()
    for t in threads:
        t.join()
    p.returncode = os.waitstatus_to_exitcode(status)
    rss = usage.ru_maxrss if sys.platform == "darwin" else usage.ru_maxrss * 1024
    rc = "timeout" if timed_out else p.returncode
    return Result(rc, chunks["out"].decode("utf-8", "replace"),
                  chunks["err"].decode("utf-8", "replace")), rss


def assert_clean_exit(r, allowed=(0, 1, 2)):
    assert r.rc in allowed, r
    assert TRACEBACK not in r.err, r.err[-2000:]
    assert TRACEBACK not in r.out, r.out[-2000:]


# --------------------------------------------------------------------------- zip surgery

def rewrite_zip(src, dst, replace=None, extra=(), drop=()):
    """Copy src -> dst member by member. replace: {name: bytes}; extra: [(name, bytes)] appended
    (a name already present gives a duplicate member on purpose); drop: names to omit."""
    replace = replace or {}
    with zipfile.ZipFile(src) as zin, warnings.catch_warnings():
        warnings.simplefilter("ignore")  # zipfile warns on intentional duplicate names
        with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
            for name in zin.namelist():
                if name in drop:
                    continue
                zout.writestr(name, replace.get(name, zin.read(name)))
            for name, data in extra:
                zout.writestr(name, data)
    return Path(dst)


def add_rel(rels_xml, rid, rtype, target, external=False):
    mode = ' TargetMode="External"' if external else ""
    rel = f'<Relationship Id="{rid}" Type="{rtype}" Target="{target}"{mode}/>'
    return rels_xml.replace(b"</Relationships>", rel.encode() + b"</Relationships>")


def dangling_rel_deck(path, tmp_path, n=3):
    """Valid basic deck whose slide 2 rels hold an internal image rel to a missing member."""
    base = build_basic_deck(tmp_path / f"{Path(path).stem}_base.pptx", n=n)
    with zipfile.ZipFile(base) as z:
        rels = z.read("ppt/slides/_rels/slide2.xml.rels")
    return rewrite_zip(base, path, replace={
        "ppt/slides/_rels/slide2.xml.rels":
            add_rel(rels, "rId90", RT_IMAGE, "../media/TEST_MOCK_missing.png")})


def duplicate_member_deck(path, tmp_path, n=3):
    """Valid basic deck with a second, different ppt/slides/slide2.xml member appended."""
    base = build_basic_deck(tmp_path / f"{Path(path).stem}_base.pptx", n=n)
    with zipfile.ZipFile(base) as z:
        xml = z.read("ppt/slides/slide2.xml")
    return rewrite_zip(base, path, extra=[
        ("ppt/slides/slide2.xml", xml.replace(b"title2word", b"TEST_MOCK_dupword"))])


def seeded_bytes(n, seed):
    return random.Random(seed).randbytes(n)


def files_under(root):
    root = Path(root)
    return sorted(str(p.relative_to(root)) for p in root.rglob("*")) if root.exists() else []
