"""`--format json`: one {"ok","code","message","data"} object on stdout for any `deck` command.

Same contract as agent-mesh docs/cli-json.md (copy in docs/cli-json.md). Existing per-command
`--json` flags (lint, check, diff: a bare payload; extract: a file path) are unchanged; the envelope
is the new, uniform layer on top of them. Without `--format json` nothing here runs.

Exit codes in this mode: 0 ok, 1 other (findings, differs, internal), 2 usage / bad input,
3 config (command not installed), 6 not found. (4 network and 5 auth do not occur in deckkit.)
"""
import contextlib
import io
import json
import os
import re
import sys

NOT_FOUND = re.compile(r"not found|no such file|not a file", re.I)
# commands whose own --json flag gives a machine-readable payload; the envelope asks for it
INJECT_JSON = {"lint", "check", "diff"}


def split_format(argv):
    """-> (argv without --format X / --format=X, 'json' | 'text' | None). Last one wins; a bad value stays an error."""
    out, fmt, i = [], None, 0
    while i < len(argv):
        a = argv[i]
        if a == "--format" and i + 1 < len(argv):
            fmt, i = argv[i + 1], i + 2
            continue
        if a.startswith("--format="):
            fmt, i = a.split("=", 1)[1], i + 1
            continue
        out.append(a)
        i += 1
    return out, fmt


def envelope(ok, code, message, data=None):
    return {"ok": bool(ok), "code": code, "message": message, "data": data or {}}


def emit(env, stream=None):
    print(json.dumps(env, ensure_ascii=False), file=stream or sys.stdout)


def _parse_json(text):
    try:
        return json.loads(text)
    except ValueError:
        return None


def shape(cmd, rest, out):
    """The data object for a command's captured stdout."""
    text = out.rstrip("\n")
    if cmd in INJECT_JSON or cmd == "push":
        parsed = _parse_json(text)
        if isinstance(parsed, list):
            return {"findings": parsed, "count": len(parsed)}
        if isinstance(parsed, dict):
            return parsed
    if cmd == "md5":
        lines = [ln for ln in text.splitlines() if ln]
        if len(lines) == 1 and "  " not in lines[0]:
            return {"md5": lines[0]}
        return {"files": [{"md5": ln.split("  ", 1)[0], "path": ln.split("  ", 1)[1]} for ln in lines if "  " in ln]}
    if cmd == "apply":
        return {"ops": text.splitlines()} if "--dry-run" in rest else {"output": text}
    if cmd == "extract":
        return {"path": text} if ("-o" in rest or "--out" in rest) else {"markdown": out}
    return {"stdout": text}


def classify(cmd, rc, err, stderr, parsed_ok):
    """-> (ok, code, exit, message) for a finished command."""
    if rc == 0:
        return True, "OK", 0, "ok"
    msg = err or (stderr.strip().splitlines()[-1] if stderr.strip() else f"{cmd} exited {rc}")
    if err is None and parsed_ok and rc == 1:
        return False, ("DIFFERS" if cmd == "diff" else "FINDINGS"), 1, f"{cmd}: exit 1 (see data)"
    if NOT_FOUND.search(msg) and rc == 2:
        return False, "NOT_FOUND", 6, msg
    if rc == 2:
        return False, "USAGE" if err is None else "BAD_INPUT", 2, msg
    return False, "ERROR", 1, msg


def run(cmd, rest, invoke):
    """Run `invoke(cmd, rest)` (-> rc, may raise) with stdout/stderr captured; print the envelope; return the exit code.
    Captured stderr is passed through to the real stderr afterwards, so logs are not lost."""
    from deckkit.util import DeckError
    if cmd in INJECT_JSON and "--json" not in rest:
        rest = [*rest, "--json"]
    out_buf, err_buf = io.StringIO(), io.StringIO()
    err, rc, internal = None, 1, False
    try:
        with contextlib.redirect_stdout(out_buf), contextlib.redirect_stderr(err_buf):
            rc = invoke(cmd, rest)
    except DeckError as e:
        rc, err = e.code, e.message
    except SystemExit as e:
        rc = 0 if e.code is None else e.code if isinstance(e.code, int) else 1
        if not isinstance(e.code, (int, type(None))):
            err = str(e.code)
    except KeyboardInterrupt:
        sys.stderr.write(err_buf.getvalue())
        return 130
    except Exception as e:  # noqa: BLE001 - same last line of defence as cli.main
        if os.environ.get("DECKKIT_DEBUG"):
            raise
        what = str(e).splitlines()[0] if str(e) else ""
        rc, err, internal = 1, f"unexpected {type(e).__name__}: {what}", True
    stderr = err_buf.getvalue()
    sys.stderr.write(stderr)
    if err is not None and not stderr:
        print(f"deck {cmd}: {err}", file=sys.stderr)
    data = shape(cmd, rest, out_buf.getvalue())
    parsed_ok = cmd in INJECT_JSON and ("findings" in data or "identical" in data)
    if internal:
        env, code = envelope(False, "INTERNAL", err, data), 1
    else:
        ok, c, code, msg = classify(cmd, rc, err, stderr, parsed_ok)
        env = envelope(ok, c, msg, data)
    emit(env)
    return code
