# CLI JSON contract (agent-mesh, claude-bridges, deckkit)

(copy of agent-mesh/docs/cli-json.md; deckkit section at the end)

Shared by the agent-facing CLIs so a retrying agent branches on a `code`, not on prose.
Origin: OfficeCLI's structured output with stable error codes.

- Opt in with `--json` (agent-mesh, claude-bridges) or `--format json` (deckkit has both). Without it the default
  text output and its exit codes are unchanged; existing callers and hooks are not affected.
- With the flag, stdout carries exactly one JSON object and nothing else:
  `{"ok": bool, "code": "<UPPER_SNAKE>", "message": str, "data": {...}}`
  `ok:true` -> code `OK`, `data` holds the result. `ok:false` -> code names the failure, `data` may hold detail
  (e.g. `hub_code`, `status`). Logs, progress and usage text go to stderr.
- Exit codes with the flag (text mode keeps its legacy 0/1/2):
  0 ok | 1 other failure | 2 usage (bad flags/args) | 3 config (nothing configured, bad config)
  4 network (peer/hub unreachable, timeout) | 5 auth (401/403, key missing/rejected) | 6 not found (file, id, recipient)
- Codes are append-only: a code, once shipped, keeps its meaning. Common ones: OK, USAGE, NO_HUB_CONFIGURED,
  BAD_HUB_URL, HUB_UNREACHABLE, AUTH_FAILED, NOT_FOUND, HUB_<HUBCODE> (hub refused, `data.hub_code`), INTERNAL.
- Per-repo specifics (agent-mesh): `mesh send|peers|doctor|report --json`; `doctor` returns ok:false/code
  DOCTOR_WARN/exit 1 when it has warnings, with every finding in `data.findings`.

## deckkit

`deck <command> ... --format json` (or `--format=json`) works on every command and on `deck help [topic]`. The
per-command `--json` flags (lint, check, diff: bare payload; extract: a file path) are older and unchanged, so
existing callers keep working. Text exit codes keep deckkit's own 0 / 1 (error, findings) / 2 (usage, bad input).
With `--format json`: findings -> `FINDINGS` (exit 1, `data.findings`), `deck diff --exit-code` -> `DIFFERS` (1),
bad pptx / usage -> `BAD_INPUT` / `USAGE` (2), missing file or help topic -> `NOT_FOUND` (6), crash -> `INTERNAL` (1).
Data: lint/check `findings`, diff the diff object, push its result object, md5 `md5` or `files`, apply `output` / `ops`,
extract `markdown` or `path`, help `topics` / `topic`+`text`; other commands `stdout`. stderr logs pass through.
