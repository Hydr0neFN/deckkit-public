"""`deck <cmd> ...` dispatcher. Each command module exposes main(argv) -> int."""
import hashlib
import importlib
import os
import sys
from pathlib import Path

from deckkit import __version__, envelope
from deckkit.util import IS_WIN, DeckError

COMMANDS = {
    "extract": "pptx -> compact Markdown/JSON",
    "apply": "apply a YAML spec of edit ops",
    "lint": "deterministic layout/text checks",
    "render": "export PDF + PNGs + contact sheet",
    "animate": "add transitions/builds from a plan",
    "push": "md5-guarded, backed-up copy onto a shared file",
    "diff": "per-slide text diff of two decks",
    "check": "package validator: rels, ids, repair denylist, --xsd",
    "md5": "print the md5 of file(s)",
}
HELP_LINE = "help     on-demand reference: deck help ops|review|engines|push"


def _usage():
    lines = ["usage: deck <command> [args]   (deck <command> --help for details)", "", "commands:"]
    lines += [f"  {name:<8} {desc}" for name, desc in COMMANDS.items()]
    lines.append("  " + HELP_LINE)
    return "\n".join(lines)


def _md5_main(argv):
    if not argv or argv[0] in ("-h", "--help"):
        print("usage: deck md5 FILE [FILE ...]\n"
              "prints the bare md5 for one file, '<md5>  <path>' lines for several")
        return 0 if argv else 2
    sums = []
    for name in argv:
        path = Path(name)
        if not path.is_file():
            print(f"deck md5: not a file: {name}", file=sys.stderr)
            return 2
        h = hashlib.md5()
        with open(path, "rb") as f:
            for chunk in iter(lambda: f.read(1 << 20), b""):
                h.update(chunk)
        sums.append((h.hexdigest(), name))
    if len(sums) == 1:
        print(sums[0][0])
    else:
        for digest, name in sums:
            print(f"{digest}  {name}")
    return 0


def _exit_code(e):
    """Map a SystemExit to an int: None -> 0, int as is, message -> printed, 1."""
    if e.code is None:
        return 0
    if isinstance(e.code, int):
        return e.code
    print(e.code, file=sys.stderr)
    return 1


def _invoke(cmd, rest):
    """Run one known command; -> rc. Raises what the command raises (DeckError, SystemExit, ...)."""
    if cmd == "md5":
        return _md5_main(rest)
    try:
        mod = importlib.import_module(f"deckkit.{cmd}")
    except ModuleNotFoundError as e:
        if e.name != f"deckkit.{cmd}":
            raise
        print(f"deck: command {cmd!r} is not installed", file=sys.stderr)
        return 1
    rc = mod.main(rest)
    return 0 if rc is None else int(rc)


def _main_json(cmd, rest):
    """`--format json`: the same commands, one envelope on stdout (deckkit/envelope.py)."""
    if cmd in ("-h", "--help"):
        envelope.emit(envelope.envelope(True, "OK", "commands", {"commands": [{"name": n, "summary": d} for n, d in COMMANDS.items()] + [{"name": "help", "summary": HELP_LINE.split(None, 1)[1]}]}))
        return 0
    if cmd == "--version":
        envelope.emit(envelope.envelope(True, "OK", __version__, {"version": __version__}))
        return 0
    if cmd == "help":
        from deckkit import helptext
        env, rc = helptext.show_json(rest)
        envelope.emit(env)
        return rc
    if cmd not in COMMANDS:
        print(f"deck: unknown command {cmd!r}\n{_usage()}", file=sys.stderr)
        envelope.emit(envelope.envelope(False, "USAGE", f"unknown command {cmd!r}", {"commands": list(COMMANDS)}))
        return 2
    return envelope.run(cmd, rest, _invoke)


def main(argv=None):
    argv = list(sys.argv[1:] if argv is None else argv)
    if IS_WIN:
        for stream in (sys.stdout, sys.stderr):
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")
            except (AttributeError, ValueError):
                pass
    if not argv:
        print(_usage(), file=sys.stderr)
        return 2
    argv, fmt = envelope.split_format(argv)
    if fmt not in (None, "text", "json"):
        print(f"deck: --format must be text or json, not {fmt!r}", file=sys.stderr)
        return 2
    as_json = fmt == "json"
    if not argv:
        if as_json:
            envelope.emit(envelope.envelope(False, "USAGE", "no command given", {"commands": list(COMMANDS)}))
        print(_usage(), file=sys.stderr)
        return 2
    cmd, rest = argv[0], argv[1:]
    if as_json:
        return _main_json(cmd, rest)
    if cmd in ("-h", "--help"):
        print(_usage())
        return 0
    if cmd == "--version":
        print(__version__)
        return 0
    if cmd == "help":
        from deckkit import helptext
        return helptext.show(rest)
    if cmd not in COMMANDS:
        print(f"deck: unknown command {cmd!r}\n{_usage()}", file=sys.stderr)
        return 2
    try:
        return _invoke(cmd, rest)
    except DeckError as e:
        print(f"deck {cmd}: {e.message}", file=sys.stderr)
        return e.code
    except SystemExit as e:
        return _exit_code(e)
    except KeyboardInterrupt:
        return 130
    except Exception as e:  # noqa: BLE001 - last line of defence: no traceback unless asked for
        if os.environ.get("DECKKIT_DEBUG"):
            raise
        what = str(e).splitlines()[0] if str(e) else ""
        print(f"deck {cmd}: unexpected {type(e).__name__}: {what}\n"
              f"set DECKKIT_DEBUG=1 for the traceback", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
