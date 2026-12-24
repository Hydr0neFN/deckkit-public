"""Acceptance: push (P1-P4)."""
import importlib
import re
from pathlib import Path

import pytest

from conftest import build_basic_deck, find_json, md5_file, snapshot

BACKUP_NAME = re.compile(r"^target before push \d{4}-\d{2}-\d{2} \d{4}( .*)?\.pptx$")


@pytest.fixture
def setup(tmp_path):
    work_dir, share = tmp_path / "work", tmp_path / "share"
    work_dir.mkdir()
    share.mkdir()
    work = build_basic_deck(work_dir / "work.pptx", n=3)
    target = build_basic_deck(share / "target.pptx", n=2)
    return tmp_path, work, target


def push(deck, work, target, expect, *extra):
    return deck("push", work, target, "--expect-md5", expect, "--settle", "0", *extra)


def test_P1_wrong_md5_refused(deck, setup):
    root, work, target = setup
    bk = root / "bk"
    before = snapshot(root)
    r = push(deck, work, target, "0" * 32, "--backup-dir", bk)
    assert r.rc == 1, r
    assert snapshot(root) == before
    assert not bk.exists() or not any(bk.rglob("*"))


def test_P2_success_backup_and_json(deck, setup):
    root, work, target = setup
    old = target.read_bytes()
    bk = root / "bk"
    r = push(deck, work, target, md5_file(target), "--backup-dir", bk)
    assert r.rc == 0, r
    assert target.read_bytes() == work.read_bytes()
    backups = list((bk / "backups").iterdir())
    assert len(backups) == 1 and BACKUP_NAME.match(backups[0].name), backups
    assert backups[0].read_bytes() == old
    data = find_json(r.out)
    assert {"pushed_md5", "final_md5", "backup", "restamped"} <= set(data)
    assert data["pushed_md5"] == md5_file(work)
    assert data["final_md5"] == md5_file(target)
    assert data["restamped"] is False
    assert Path(data["backup"]).name == backups[0].name


def test_P2_default_backup_dir_is_work_dir(deck, setup):
    root, work, target = setup
    old = target.read_bytes()
    r = push(deck, work, target, md5_file(target))
    assert r.rc == 0, r
    backups = list((work.parent / "backups").iterdir())
    assert len(backups) == 1 and backups[0].read_bytes() == old


def test_P3_target_changed_before_copy(deck, setup, monkeypatch):
    """Simulates OneDrive changing TARGET right after the first md5 check: the md5 helper in
    deckkit.util mutates the target the first time it is asked for the target's md5."""
    root, work, target = setup
    util = importlib.import_module("deckkit.util")
    push_mod = importlib.import_module("deckkit.push")
    real = util.md5
    state = {"calls": 0}
    changed = b"TEST_MOCK changed by sync client"

    def fake(path, *a, **kw):
        res = real(path, *a, **kw)
        if Path(path).resolve() == target.resolve():
            state["calls"] += 1
            if state["calls"] == 1:
                target.write_bytes(changed)
        return res

    monkeypatch.setattr(util, "md5", fake)
    if getattr(push_mod, "md5", None) is real:
        monkeypatch.setattr(push_mod, "md5", fake)
    r = push(deck, work, target, md5_file(target), "--backup-dir", root / "bk")
    if state["calls"] == 0:
        pytest.fail("push did not hash TARGET via deckkit.util.md5; P3 cannot be simulated")
    assert r.rc == 1, r
    assert target.read_bytes() == changed


def test_P4_nothing_deleted(deck, setup):
    root, work, target = setup
    bk = root / "bk"
    (bk / "backups").mkdir(parents=True)
    (bk / "backups" / "target before push 2000-01-01 0000.pptx").write_bytes(b"TEST_MOCK old")
    before = set(snapshot(root))
    r1 = push(deck, work, target, "f" * 32, "--backup-dir", bk)
    assert r1.rc == 1
    r2 = push(deck, work, target, md5_file(target), "--backup-dir", bk)
    assert r2.rc == 0, r2
    work2 = build_basic_deck(root / "work" / "work2.pptx", n=4)
    r3 = push(deck, work2, target, md5_file(target), "--backup-dir", bk)
    assert r3.rc == 0, r3
    after = snapshot(root)
    assert before <= set(after), f"files disappeared: {before - set(after)}"
    assert (bk / "backups" / "target before push 2000-01-01 0000.pptx").read_bytes() == \
        b"TEST_MOCK old"
    # two successful pushes (possibly within the same minute) keep two distinct backups
    assert len(list((bk / "backups").iterdir())) == 3
