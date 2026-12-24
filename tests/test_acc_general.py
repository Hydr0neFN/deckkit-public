"""Acceptance: General (G1-G4)."""
import hashlib

import pytest

from conftest import (build_basic_deck, build_picture_deck, check_package, make_png, md5_file,
                      write_spec, write_yaml, shape_by_name)
from pptx import Presentation

COMMANDS = ["extract", "apply", "lint", "render", "animate", "push", "diff", "md5"]


def _plan_for(path):
    prs = Presentation(str(path))
    body = shape_by_name(prs.slides[1], "Body 2").shape_id
    return {"slides": {2: {"builds": [{"shapes": [body]}]}}}


def _argv_for(cmd, tmp_path, src):
    """argv for a normal, successful run of cmd on src (input of interest = src)."""
    out = tmp_path / "out"
    out.mkdir(exist_ok=True)
    if cmd == "extract":
        return [src, "-o", out / "deck.md", "--json", out / "deck.json"]
    if cmd == "apply":
        spec = write_spec(tmp_path / "spec.yaml",
                          [{"op": "set_text", "slide": 1, "shape": "title", "text": "Changed"}])
        return [src, spec, "-o", out / "o.pptx"]
    if cmd == "lint":
        return [src, "--json"]
    if cmd == "diff":
        other = build_basic_deck(tmp_path / "other.pptx", n=2)
        return [src, other]
    if cmd == "animate":
        plan = write_yaml(tmp_path / "plan.yaml", _plan_for(src))
        return [src, plan, "-o", out / "o.pptx"]
    if cmd == "push":
        target = build_basic_deck(tmp_path / "target.pptx", n=2)
        return [src, target, "--expect-md5", md5_file(target), "--backup-dir", tmp_path / "bk",
                "--settle", "0"]
    raise AssertionError(cmd)


@pytest.mark.parametrize("cmd", ["extract", "apply", "lint", "diff", "animate", "push"])
def test_G1_input_unchanged(deck, tmp_path, cmd):
    src = build_basic_deck(tmp_path / "in.pptx", n=3)
    before = md5_file(src)
    r = deck(cmd, *_argv_for(cmd, tmp_path, src))
    assert r.rc in (0, 1), r
    assert md5_file(src) == before


def test_G1_input_unchanged_apply_dry_run(deck, tmp_path):
    src = build_basic_deck(tmp_path / "in.pptx", n=3)
    before = md5_file(src)
    spec = write_spec(tmp_path / "spec.yaml",
                      [{"op": "delete", "slides": [2]}])
    r = deck("apply", src, spec, "-o", tmp_path / "o.pptx", "--dry-run")
    assert r.rc == 0, r
    assert md5_file(src) == before


@pytest.mark.soffice
def test_G1_input_unchanged_render(deck, tmp_path):
    src = build_basic_deck(tmp_path / "in.pptx", n=3)
    before = md5_file(src)
    r = deck("render", src, "-o", tmp_path / "out", "--engine", "soffice", "--slides", "2,3")
    assert r.rc == 0, r
    assert md5_file(src) == before


@pytest.mark.parametrize("cmd", COMMANDS)
def test_G2_help_exits_zero(deck, cmd):
    r = deck("cli", cmd, "--help")
    assert r.rc == 0, r
    assert r.out.strip() or r.err.strip()


@pytest.mark.parametrize("cmd", [c for c in COMMANDS if c != "md5"])
def test_G2_module_help_exits_zero(deck, cmd):
    r = deck(cmd, "--help")
    assert r.rc == 0, r


def test_G2_unknown_command_exits_2(deck):
    r = deck("cli", "TEST_MOCK_nosuchcmd")
    assert r.rc == 2, r


def test_G2_no_command_is_usage_error(deck):
    r = deck("cli")
    assert r.rc == 2, r


def test_G2_md5_command(deck, tmp_path):
    f = tmp_path / "x.bin"
    f.write_bytes(b"deckkit md5 probe")
    r = deck("cli", "md5", f)
    assert r.rc == 0, r
    assert hashlib.md5(b"deckkit md5 probe").hexdigest() in r.out


def _same_path_variants(src):
    return [str(src), str(src.parent / ".." / src.parent.name / src.name)]


@pytest.mark.parametrize("variant", [0, 1], ids=["literal", "unnormalised"])
@pytest.mark.parametrize("cmd", ["extract", "apply", "animate"])
def test_G3_output_equal_input_refused(deck, tmp_path, cmd, variant):
    src = build_basic_deck(tmp_path / "in.pptx", n=3)
    before = md5_file(src)
    same = _same_path_variants(src)[variant]
    if cmd == "extract":
        argv = [src, "-o", same]
    elif cmd == "apply":
        spec = write_spec(tmp_path / "spec.yaml",
                          [{"op": "set_text", "slide": 1, "shape": "title", "text": "X"}])
        argv = [src, spec, "-o", same]
    else:
        argv = [src, write_yaml(tmp_path / "plan.yaml", _plan_for(src)), "-o", same]
    r = deck(cmd, *argv)
    assert r.rc == 2, r
    assert md5_file(src) == before


def test_G4_apply_output_package_valid(deck, tmp_path):
    png = make_png(tmp_path / "a.png", 400, 200)
    png2 = make_png(tmp_path / "b.png", 300, 300, (20, 20, 200))
    src = build_picture_deck(tmp_path / "in.pptx", png, n=4)
    spec = write_spec(tmp_path / "spec.yaml", [
        {"op": "duplicate", "slide": 2, "after": 4},
        {"op": "image", "slide": 2, "shape": "Pic", "path": str(png2)},
        {"op": "notes", "slide": 1, "text": "new notes"},
        {"op": "delete", "slides": [3]},
        {"op": "add_slide", "layout": "Title Only", "after": 1, "title": "Added"},
    ])
    out = tmp_path / "o.pptx"
    r = deck("apply", src, spec, "-o", out)
    assert r.rc == 0, r
    check_package(out)


def test_G4_animate_output_package_valid(deck, tmp_path):
    src = build_basic_deck(tmp_path / "in.pptx", n=3)
    out = tmp_path / "o.pptx"
    r = deck("animate", src, write_yaml(tmp_path / "plan.yaml", _plan_for(src)), "-o", out)
    assert r.rc == 0, r
    check_package(out)
