"""`deck ... --format json`: one {ok,code,message,data} object on stdout (docs/cli-json.md); text mode unchanged."""
import json

from deckkit import cli
from conftest import build_basic_deck


def run(capsys, *argv):
    capsys.readouterr()
    try:
        rc = cli.main([str(a) for a in argv])
    except SystemExit as e:
        rc = e.code
    out, err = capsys.readouterr()
    return rc, out, err


def one(out):
    lines = out.strip().splitlines()
    assert len(lines) == 1, out
    env = json.loads(lines[0])
    assert set(env) == {"ok", "code", "message", "data"}
    return env


def test_help_json_lists_topics(capsys):
    rc, out, _ = run(capsys, "help", "--format", "json")
    env = one(out)
    assert rc == 0 and env["ok"] and env["code"] == "OK"
    assert [t["name"] for t in env["data"]["topics"]] == ["ops", "review", "engines", "push"]


def test_help_topic_json_and_unknown_topic(capsys):
    rc, out, _ = run(capsys, "help", "ops", "--format=json")
    env = one(out)
    assert rc == 0 and env["data"]["topic"] == "ops" and "set_text" in env["data"]["text"]
    rc, out, _ = run(capsys, "help", "TEST_MOCK_nope", "--format", "json")
    env = one(out)
    assert rc == 6 and env["code"] == "NOT_FOUND" and not env["ok"]


def test_text_mode_help_is_unchanged(capsys):
    rc, out, _ = run(capsys, "help")
    assert rc == 0 and out.startswith("usage: deck help [topic]") and not out.lstrip().startswith("{")


def test_bad_format_value_and_unknown_command(capsys):
    rc, out, err = run(capsys, "help", "--format", "xml")
    assert rc == 2 and out == "" and "--format must be" in err
    rc, out, _ = run(capsys, "bogus", "--format", "json")
    env = one(out)
    assert rc == 2 and env["code"] == "USAGE"


def test_md5_json(capsys, tmp_path):
    f = tmp_path / "a.txt"
    f.write_text("hello")
    rc, out, _ = run(capsys, "md5", f, "--format", "json")
    env = one(out)
    assert rc == 0 and env["data"]["md5"] == "5d41402abc4b2a76b9719d911017c592"
    rc, out, _ = run(capsys, "md5", tmp_path / "missing", "--format", "json")
    env = one(out)
    assert rc == 6 and env["code"] == "NOT_FOUND"


def test_check_and_lint_json_envelopes(capsys, tmp_path):
    p = tmp_path / "d.pptx"
    build_basic_deck(p, n=2)
    rc, out, _ = run(capsys, "check", p, "--format", "json")
    env = one(out)
    assert rc == 0 and env["ok"] and env["data"]["findings"] == []
    rc, out, _ = run(capsys, "lint", p, "--format", "json")
    env = one(out)
    assert env["code"] in ("OK", "FINDINGS") and isinstance(env["data"]["findings"], list)
    assert rc == (0 if env["ok"] else 1)
    # legacy flag keeps its bare list
    rc, out, _ = run(capsys, "lint", p, "--json")
    assert isinstance(json.loads(out), list)


def test_diff_json_and_missing_input(capsys, tmp_path):
    a, b = tmp_path / "a.pptx", tmp_path / "b.pptx"
    build_basic_deck(a, n=2)
    build_basic_deck(b, n=3)
    rc, out, _ = run(capsys, "diff", a, b, "--format", "json")
    env = one(out)
    assert rc == 0 and env["data"]["slides_a"] == 2 and env["data"]["slides_b"] == 3
    rc, out, _ = run(capsys, "diff", a, b, "--exit-code", "--format", "json")
    env = one(out)
    assert rc == 1 and env["code"] == "DIFFERS" and not env["ok"] and env["data"]["identical"] is False
    rc, out, _ = run(capsys, "diff", a, tmp_path / "zzz.pptx", "--format", "json")
    assert rc == 6 and one(out)["code"] == "NOT_FOUND"


def test_bad_input_and_usage_exit_codes(capsys, tmp_path):
    bad = tmp_path / "bad.pptx"
    bad.write_bytes(b"not a zip")
    rc, out, _ = run(capsys, "check", bad, "--format", "json")
    env = one(out)
    assert rc == 2 and env["code"] == "BAD_INPUT" and not env["ok"]
    rc, out, _ = run(capsys, "lint", "--format", "json")
    assert rc == 2 and one(out)["code"] == "USAGE"
