"""Shared helpers for the hardening tests H2, H17-H22 (tests/test_harden2_*.py). No tests here.

Public interface only: deckkit.cli.main(argv) (the `deck` console script), the files it writes,
stdout/stderr. Corrupt fixtures are built in tmp_path by rewriting a python-pptx deck with
zipfile + lxml.
"""
import json
import re
import traceback
import warnings
import zipfile
from pathlib import Path

import pytest
from lxml import etree

from conftest import NS, Result, find_json

NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types"
NS_P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"
RT_SLIDE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"
RT_LAYOUT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout"
RT_IMAGE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"


@pytest.fixture
def cli(capsys):
    """cli("check", path, "--json") -> Result. Runs deckkit.cli.main like the `deck` script.

    An uncaught exception is reported as rc=None with the traceback in err, so a test fails on
    its assertion (missing behaviour) instead of erroring.
    """
    from deckkit.cli import main

    def _run(*argv):
        capsys.readouterr()
        try:
            with warnings.catch_warnings():
                warnings.simplefilter("ignore")
                rc = main([str(a) for a in argv])
        except SystemExit as e:
            rc = 0 if e.code is None else (e.code if isinstance(e.code, int) else 1)
        except Exception:
            out, err = capsys.readouterr()
            return Result(None, out, err + traceback.format_exc())
        out, err = capsys.readouterr()
        return Result(rc, out, err)
    return _run


# --------------------------------------------------------------------------- zip / xml surgery

def rewrite_zip(src, dst, edit=None, add=(), drop=()):
    """Copy src -> dst member by member (same order); edit = {name: fn(bytes) -> bytes},
    add = [(name, bytes)] appended at the end (duplicate names allowed), drop = names left out."""
    edit = edit or {}
    with zipfile.ZipFile(src) as zin, warnings.catch_warnings():
        warnings.simplefilter("ignore")  # "Duplicate name" is the point of some fixtures
        with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
            for info in zin.infolist():
                if info.filename in drop:
                    continue
                data = zin.read(info.filename)
                if info.filename in edit:
                    data = edit[info.filename](data)
                zout.writestr(info.filename, data)
            for name, data in add:
                zout.writestr(name, data)
    return Path(dst)


def xml_edit(fn):
    """Wrap fn(root) (mutates an lxml root) into a bytes -> bytes edit for rewrite_zip."""
    def _edit(data):
        root = etree.fromstring(data)
        fn(root)
        return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
    return _edit


def read_member(path, name):
    with zipfile.ZipFile(path) as z:
        return z.read(name)


def rels_name(partname):
    """'ppt/slides/slide3.xml' -> 'ppt/slides/_rels/slide3.xml.rels'."""
    d, f = partname.rsplit("/", 1)
    return f"{d}/_rels/{f}.rels"


def q(prefix, tag):
    return f"{{{NS[prefix]}}}{tag}"


# --------------------------------------------------------------------------- check output

def check_findings(cli, path, *extra):
    """Run `deck check PATH --json`; return (Result, findings list). JSON may be a bare list or
    an object with a "findings" list (both accepted; see handoff)."""
    r = cli("check", path, "--json", *extra)
    data = find_json(r.out) if r.out.strip() else None
    if isinstance(data, dict):
        data = data.get("findings")
    return r, data


def extract_md(cli, path, tmp_path, name="x.md"):
    out = Path(tmp_path) / name
    r = cli("extract", path, "-o", out)
    assert r.rc == 0, r
    return out.read_text(encoding="utf-8")


def extract_titles(md):
    """[(n, title)] from the extract Markdown (`## S<n> ...` then `title: ...`)."""
    slides, cur = [], None
    for line in md.splitlines():
        m = re.match(r"## S(\d+)\b", line)
        if m:
            cur = [int(m.group(1)), None]
            slides.append(cur)
        elif cur is not None and cur[1] is None and line.startswith("title: "):
            cur[1] = line[len("title: "):].strip()
    return [tuple(s) for s in slides]


def dumps(obj):
    return json.dumps(obj, ensure_ascii=False)
