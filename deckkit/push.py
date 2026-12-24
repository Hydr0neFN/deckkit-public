"""deck push WORK.pptx TARGET.pptx --expect-md5 MD5 [--backup-dir DIR] [--settle 60]

md5-guarded copy of WORK onto a shared (OneDrive/SharePoint/Teams) file. Generalised from
r11_push.py. The target is hashed twice (before the backup and right before the copy), so a sync
client changing it in between aborts the push. The copy itself is deliberately not atomic: an
atomic temp+rename inside a synced folder would upload the temp file; the TOCTOU window is the
copy. Nothing is ever deleted or overwritten except TARGET.
"""
import argparse
import json
import shutil
import sys
import time
from datetime import datetime
from pathlib import Path

from deckkit import util

POLL_S = 5


def log(msg):
    print(msg, file=sys.stderr)


def backup_path(backup_dir, target, now):
    """<backup_dir>/backups/<target stem> before push <YYYY-MM-DD HHMM>[ n].pptx, never an
    existing file (two pushes in the same minute get ' 2', ' 3', ...)."""
    folder = Path(backup_dir) / "backups"
    folder.mkdir(parents=True, exist_ok=True)
    base = f"{target.stem} before push {now:%Y-%m-%d %H%M}"
    cand, n = folder / f"{base}.pptx", 1
    while cand.exists():
        n += 1
        cand = folder / f"{base} {n}.pptx"
    return cand


def main(argv=None):
    ap = argparse.ArgumentParser(prog="deck push", description=__doc__.split("\n\n")[0])
    ap.add_argument("work", help="the finished deck to push")
    ap.add_argument("target", help="shared file to overwrite")
    ap.add_argument("--expect-md5", required=True, help="md5 the target must have right now")
    ap.add_argument("--backup-dir", help="default: WORK's directory (backup goes in ./backups/)")
    ap.add_argument("--settle", type=float, default=60,
                    help="seconds to watch the target for sync re-stamping (default 60)")
    a = ap.parse_args(argv)

    work, target = Path(a.work), Path(a.target)
    if not work.is_file():
        log(f"work file not found: {work}")
        return 2
    if not target.is_file():
        log(f"target file not found: {target}")
        return 2
    if work.resolve() == target.resolve():
        log("refusing to push a file onto itself")
        return 2
    expect = a.expect_md5.strip().lower()

    before = util.md5(target)
    if before != expect:
        log(f"target moved: md5 {before}, expected {expect}; nothing written")
        return 1

    try:  # a target we cannot write must not cost a backup (nothing changes on failure)
        with open(target, "r+b"):
            pass
    except OSError as e:
        log(f"target not writable: {target}: {e.strerror or e}; nothing written")
        return 1

    bk = backup_path(a.backup_dir or work.resolve().parent, target, datetime.now())
    shutil.copyfile(target, bk)
    log(f"backup: {bk}")

    again = util.md5(target)
    if again != expect:
        log(f"target changed while backing up: md5 {again}, expected {expect}; target not "
            f"overwritten (backup kept: {bk})")
        return 1

    try:
        shutil.copyfile(work, target)
    except OSError as e:
        log(f"copy onto {target} failed: {e.strerror or e}; backup kept: {bk}")
        return 1
    pushed = util.md5(work)
    last = util.md5(target)
    restamped = last != pushed
    if restamped:
        log(f"target md5 differs right after the copy: {last}")
    deadline = time.monotonic() + max(a.settle, 0)
    while time.monotonic() < deadline:
        time.sleep(min(POLL_S, max(deadline - time.monotonic(), 0)))
        cur = util.md5(target)
        if cur != last:
            log(f"target changed (sync re-stamp): {last} -> {cur}")
            last, restamped = cur, True
    print(json.dumps({"pushed_md5": pushed, "final_md5": last, "backup": str(bk),
                      "restamped": restamped}))
    return 0


if __name__ == "__main__":
    sys.exit(main())
