"""Regression tests for slice B critic r1: signals and interruptions must not leave PowerPoint,
child processes or per-run folders behind (render.py cleanup paths).

The non-heavy tests drive render in a child interpreter with HOME pointed at tmp_path (so the
PowerPoint container is a throwaway folder), a fake export script (`sleep`) and a fake osascript;
the real PowerPoint is never touched. The heavy test uses the real PowerPoint.
"""
import os
import signal
import subprocess
import sys
import textwrap
import time
import uuid
from pathlib import Path

import pytest

from conftest import build_basic_deck
from test_harden_common import CLI_BOOT
from test_harden_render import PPT_PROC, _osascript, _pids, _ppt_running, _wait, mac_only

REPO = Path(__file__).resolve().parents[1]

CHILD = textwrap.dedent("""
    import sys
    from pathlib import Path
    from deckkit import render
    render.SCRIPTS = Path(sys.argv[1])
    render.pick_engine = lambda requested: ("powerpoint", "test")
    sys.exit(render.main(["--engine", "powerpoint", sys.argv[2], "-o", sys.argv[3]]))
""")


def _fake_setup(tmp_path, sleep_s):
    scripts = tmp_path / "TEST_MOCK_scripts"
    scripts.mkdir()
    (scripts / "ppt_export_mac.sh").write_text(f"#!/bin/zsh\nsleep {sleep_s}\n")
    fakebin = tmp_path / "TEST_MOCK_fakebin"
    fakebin.mkdir()
    osa = fakebin / "osascript"
    osa.write_text("#!/bin/sh\nexit 1\n")
    osa.chmod(0o755)
    home = tmp_path / "TEST_MOCK_home"
    container = home / "Library/Containers/com.microsoft.Powerpoint/Data/tmp/pptx-export"
    container.mkdir(parents=True)
    env = dict(os.environ, HOME=str(home), PATH=f"{fakebin}{os.pathsep}{os.environ['PATH']}")
    env.pop("DECKKIT_PPT_DIR", None)
    src = build_basic_deck(tmp_path / "TEST_MOCK_sig.pptx", n=1)
    return scripts, env, container, src


def _sleepers(tag):
    r = subprocess.run(["pgrep", "-f", f"sleep {tag}"], capture_output=True, text=True)
    return r.stdout.split()


def _start_and_signal(tmp_path, sig):
    tag = f"37{uuid.uuid4().int % 10**6}"  # unique sleep argument: finds only our fake export
    scripts, env, container, src = _fake_setup(tmp_path, tag)
    p = subprocess.Popen([sys.executable, "-c", CHILD, str(scripts), str(src), str(tmp_path / "out")],
                         env=env, cwd=REPO, stderr=subprocess.PIPE, text=True)
    try:
        assert _wait(lambda: _sleepers(tag) and any(container.iterdir()), 30), "export never started"
        p.send_signal(sig)
        _, err = p.communicate(timeout=60)
        return p.returncode, err, tag, container
    finally:
        if p.poll() is None:
            p.kill()
            p.communicate()
        subprocess.run(["pkill", "-f", f"sleep {tag}"])


@mac_only
@pytest.mark.parametrize("sig", [signal.SIGTERM, signal.SIGHUP, signal.SIGINT])
def test_signal_during_export_kills_children_and_removes_run_folder(tmp_path, sig):
    rc, err, tag, container = _start_and_signal(tmp_path, sig)
    assert "Traceback" not in err.replace("KeyboardInterrupt", "") or sig == signal.SIGINT, err
    if sig != signal.SIGINT:
        assert rc == 128 + sig, (rc, err)
    assert _wait(lambda: not _sleepers(tag), 10), "fake export (sleep) left running"
    assert list(container.iterdir()) == [], list(container.iterdir())


def test_run_group_kills_group_on_interrupt():
    code = textwrap.dedent("""
        import sys
        from deckkit import render
        render._run_group(["/bin/sh", "-c", "sleep " + sys.argv[1]], 120)
    """)
    tag = f"38{uuid.uuid4().int % 10**6}"
    p = subprocess.Popen([sys.executable, "-c", code, tag], cwd=REPO, stderr=subprocess.PIPE, text=True)
    try:
        assert _wait(lambda: _sleepers(tag), 30), "child never started"
        p.send_signal(signal.SIGINT)
        p.communicate(timeout=60)
        assert _wait(lambda: not _sleepers(tag), 10), "sleep survived SIGINT"
    finally:
        if p.poll() is None:
            p.kill()
            p.communicate()
        subprocess.run(["pkill", "-f", f"sleep {tag}"])


def test_windows_timeout_removes_only_its_own_work_folder(tmp_path, monkeypatch):
    from deckkit import render
    other = tmp_path / "deckkit-export-parallelrun"  # a concurrent render's folder, newer than ours
    other.mkdir()
    (other / "export.pptx").write_text("x")
    seen = {}

    def fake_run(cmd, **kw):
        if cmd[0] == "taskkill":
            return subprocess.CompletedProcess(cmd, 0, "", "")
        work = Path(cmd[cmd.index("-WorkDir") + 1])
        work.mkdir()
        (work / "export.pptx").write_text("x")
        seen["work"] = work
        raise subprocess.TimeoutExpired(cmd, kw["timeout"])

    monkeypatch.setattr(render.tempfile, "gettempdir", lambda: str(tmp_path))
    monkeypatch.setattr(render.shutil, "which", lambda n: "powershell")
    monkeypatch.setattr(render, "_powerpoint_pids", lambda: set())
    monkeypatch.setattr(render.subprocess, "run", fake_run)
    with pytest.raises(RuntimeError, match="timed out"):
        render.export_powerpoint_win(tmp_path / "in.pptx", tmp_path / "out" / "o.pdf")
    assert not seen["work"].exists()
    assert (other / "export.pptx").exists()


@pytest.mark.heavy
@mac_only
def test_sigterm_during_real_powerpoint_export_quits_what_it_started(tmp_path):
    """SIGTERM mid-export: the PowerPoint render started is quit, no osascript or per-run folder left."""
    if _ppt_running():
        pytest.skip("PowerPoint is running; this branch needs it closed (not closing the user's)")
    container = Path.home() / "Library/Containers/com.microsoft.Powerpoint/Data/tmp/pptx-export"
    before = set(os.listdir(container)) if container.exists() else set()
    osa_before = _pids("osascript")
    src = build_basic_deck(tmp_path / "TEST_MOCK_sig.pptx", n=2)
    p = subprocess.Popen([sys.executable, "-c", CLI_BOOT, "render", str(src), "-o",
                          str(tmp_path / "out"), "--engine", "powerpoint"],
                         stderr=subprocess.PIPE, text=True)
    try:
        time.sleep(2.0)
        p.send_signal(signal.SIGTERM)
        p.communicate(timeout=180)
        assert p.returncode == 143, p.returncode
        assert _wait(lambda: not _ppt_running(), 60), "PowerPoint started by render still runs"
        assert _wait(lambda: not (_pids("osascript") - osa_before), 30), "osascript left running"
        after = set(os.listdir(container)) if container.exists() else set()
        assert after - before == set(), after - before
    finally:
        if p.poll() is None:
            p.kill()
            p.communicate()
        if _ppt_running():
            _osascript(f'tell application "{PPT_PROC}" to quit saving no')


# ---- slice B critic r2: a second signal during cleanup must not abort the PowerPoint quit ----------

CHILD2 = textwrap.dedent("""
    import sys
    from pathlib import Path
    from deckkit import render
    render.SCRIPTS = Path(sys.argv[1])
    render.pick_engine = lambda requested: ("powerpoint", "test")
    n, quit_mark = [0], Path(sys.argv[4])

    def fake_pgrep(name):  # not running before; "running" until the fake osascript has quit it
        n[0] += 1
        return set() if n[0] == 1 or quit_mark.exists() else {4242424}

    render._pgrep = fake_pgrep
    sys.exit(render.main(["--engine", "powerpoint", sys.argv[2], "-o", sys.argv[3]]))
""")


def _double_signal(tmp_path, first, second):
    tag = f"39{uuid.uuid4().int % 10**6}"
    scripts, env, container, src = _fake_setup(tmp_path, tag)
    log = tmp_path / "osascript.log"
    quit_mark = tmp_path / "quit.mark"
    osa = tmp_path / "TEST_MOCK_fakebin" / "osascript"
    osa.write_text(textwrap.dedent(f"""\
        #!/bin/sh
        case "$2" in
          *"quit saving no"*) sleep 0.5; touch {quit_mark} ;;
          *) echo close >> {log}; sleep 2 ;;
        esac
    """))
    p = subprocess.Popen([sys.executable, "-c", CHILD2, str(scripts), str(src), str(tmp_path / "out"),
                          str(quit_mark)], env=env, cwd=REPO, stderr=subprocess.PIPE, text=True)
    try:
        assert _wait(lambda: _sleepers(tag) and any(container.iterdir()), 30), "export never started"
        p.send_signal(first)
        assert _wait(log.exists, 30), "cleanup never started"
        p.send_signal(second)  # lands while the fake osascript runs inside the cleanup
        _, err = p.communicate(timeout=60)
        return p.returncode, err, tag, container, quit_mark
    finally:
        if p.poll() is None:
            p.kill()
            p.communicate()
        subprocess.run(["pkill", "-f", f"sleep {tag}"])


@mac_only
@pytest.mark.parametrize("first,second", [(signal.SIGTERM, signal.SIGTERM),
                                          (signal.SIGHUP, signal.SIGTERM),
                                          (signal.SIGINT, signal.SIGINT)])
def test_second_signal_during_cleanup_is_deferred_and_cleanup_completes(tmp_path, first, second):
    rc, err, tag, container, quit_mark = _double_signal(tmp_path, first, second)
    assert quit_mark.exists(), f"the PowerPoint quit step was skipped (rc {rc}): {err[-400:]}"
    assert list(container.iterdir()) == [], list(container.iterdir())
    assert _wait(lambda: not _sleepers(tag), 10), "fake export (sleep) left running"
    if first != signal.SIGINT:
        assert rc == 128 + first, (rc, err)  # the first signal's exit code stands, raised once


def test_defer_signals_records_then_raises_once_and_restores_handlers():
    from deckkit import render
    seen = []
    old = {s: signal.signal(s, lambda *a: seen.append("outer")) for s in render._defer_signals.SIGS}
    try:
        with pytest.raises(SystemExit) as ei:
            with render._defer_signals():
                os.kill(os.getpid(), signal.SIGTERM)
                os.kill(os.getpid(), signal.SIGHUP)
                assert seen == []  # recorded only, nothing ran
        assert ei.value.code == 128 + signal.SIGTERM  # the first one wins
        assert all(signal.getsignal(s) is not signal.SIG_DFL for s in old)
        os.kill(os.getpid(), signal.SIGTERM)
        assert _wait(lambda: seen == ["outer"], 2)  # previous handler is back
    finally:
        for s, h in old.items():
            signal.signal(s, h)


def test_defer_signals_leaves_ignored_signals_ignored():
    from deckkit import render
    old = signal.signal(signal.SIGINT, signal.SIG_IGN)  # e.g. `deck render ... &` from a script
    try:
        with render._defer_signals():
            os.kill(os.getpid(), signal.SIGINT)
            assert signal.getsignal(signal.SIGINT) is signal.SIG_IGN
        assert signal.getsignal(signal.SIGINT) is signal.SIG_IGN  # nothing recorded, nothing raised
    finally:
        signal.signal(signal.SIGINT, old)


def test_render_main_keeps_nohup_sighup_ignored(monkeypatch):
    from deckkit import render
    seen = []
    monkeypatch.setattr(render, "_main", lambda argv=None: seen.append(signal.getsignal(signal.SIGHUP)) or 0)
    old = signal.signal(signal.SIGHUP, signal.SIG_IGN)
    try:
        assert render.main([]) == 0
        assert seen == [signal.SIG_IGN]
    finally:
        signal.signal(signal.SIGHUP, old)


def test_defer_signals_does_not_need_sys_exception(monkeypatch):
    from deckkit import render
    monkeypatch.delattr(sys, "exception", raising=False)  # Python 3.10 (requires-python >=3.10)
    with pytest.raises(SystemExit) as ei:
        with render._defer_signals():
            os.kill(os.getpid(), signal.SIGTERM)
    assert ei.value.code == 128 + signal.SIGTERM


def test_windows_cleanup_defers_a_second_signal(tmp_path, monkeypatch):
    from deckkit import render
    calls = []

    def fake_run(cmd, **kw):
        if cmd[0] == "taskkill":
            os.kill(os.getpid(), signal.SIGTERM)  # second signal, mid-cleanup
            calls.append("taskkill")
            return subprocess.CompletedProcess(cmd, 0, "", "")
        raise KeyboardInterrupt  # the first one

    def die(signum, frame):
        raise SystemExit(128 + signum)

    pids = iter([set(), {"4242"}])
    monkeypatch.setattr(render.tempfile, "gettempdir", lambda: str(tmp_path))
    monkeypatch.setattr(render.shutil, "which", lambda n: "powershell")
    monkeypatch.setattr(render, "_powerpoint_pids", lambda: next(pids))
    monkeypatch.setattr(render.subprocess, "run", fake_run)
    old = signal.signal(signal.SIGTERM, die)
    try:
        with pytest.raises(KeyboardInterrupt):  # the first interrupt stands, nothing replaces it
            render.export_powerpoint_win(tmp_path / "in.pptx", tmp_path / "out" / "o.pdf")
    finally:
        signal.signal(signal.SIGTERM, old)
    assert calls == ["taskkill"]


@pytest.mark.heavy
@mac_only
def test_double_sigterm_during_real_powerpoint_export_quits_what_it_started(tmp_path):
    """Two SIGTERMs 0.3 s apart: the second lands in the cleanup and must not skip the quit."""
    if _ppt_running():
        pytest.skip("PowerPoint is running; this branch needs it closed (not closing the user's)")
    container = Path.home() / "Library/Containers/com.microsoft.Powerpoint/Data/tmp/pptx-export"
    before = set(os.listdir(container)) if container.exists() else set()
    osa_before = _pids("osascript")
    src = build_basic_deck(tmp_path / "TEST_MOCK_sig.pptx", n=2)
    p = subprocess.Popen([sys.executable, "-c", CLI_BOOT, "render", str(src), "-o",
                          str(tmp_path / "out"), "--engine", "powerpoint"],
                         stderr=subprocess.PIPE, text=True)
    try:
        time.sleep(2.0)
        p.send_signal(signal.SIGTERM)
        time.sleep(0.3)
        if p.poll() is None:
            p.send_signal(signal.SIGTERM)
        p.communicate(timeout=180)
        assert p.returncode == 143, p.returncode
        assert _wait(lambda: not _ppt_running(), 60), "PowerPoint started by render still runs"
        assert _wait(lambda: not (_pids("osascript") - osa_before), 30), "osascript left running"
        after = set(os.listdir(container)) if container.exists() else set()
        assert after - before == set(), after - before
    finally:
        if p.poll() is None:
            p.kill()
            p.communicate()
        if _ppt_running():
            _osascript(f'tell application "{PPT_PROC}" to quit saving no')
