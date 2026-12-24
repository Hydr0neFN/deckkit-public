"""Hardening ops item (.handoffs/HARDEN-draft.md, Not gates / Ops): `python -m deckkit` works."""
import subprocess
import sys

from conftest import build_basic_deck, md5_file

COMMANDS = ["extract", "apply", "lint", "render", "animate", "push", "diff", "md5"]


def _module(*argv, cwd):
    return subprocess.run([sys.executable, "-m", "deckkit", *map(str, argv)], capture_output=True,
                          text=True, timeout=120, cwd=cwd)


def test_ops_python_m_deckkit_help(tmp_path):
    """Ops: `python -m deckkit --help` exits 0 and lists the commands."""
    p = _module("--help", cwd=tmp_path)
    assert p.returncode == 0, p.stderr
    text = p.stdout + p.stderr
    assert all(c in text for c in COMMANDS), text


def test_ops_python_m_deckkit_runs_a_command(tmp_path):
    """Ops: `python -m deckkit md5 FILE` behaves like `deck md5 FILE`."""
    src = build_basic_deck(tmp_path / "in.pptx", n=1)
    p = _module("md5", src, cwd=tmp_path)
    assert p.returncode == 0, p.stderr
    assert md5_file(src) in p.stdout


def test_ops_python_m_deckkit_unknown_command_exits_2(tmp_path):
    """Ops: `python -m deckkit <unknown>` exits 2 like the console script (G2)."""
    p = _module("TEST_MOCK_nope", cwd=tmp_path)
    assert p.returncode == 2, (p.returncode, p.stderr)
    assert "Traceback (most recent call last)" not in p.stderr
