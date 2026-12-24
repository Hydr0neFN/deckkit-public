#!/bin/zsh
# PowerPoint .pptx -> PDF without "Grant File Access" prompts (macOS).
# render.py stages the copy in a per-run folder of PowerPoint's own sandbox container and owns the
# lifecycle: this script only opens that staged copy, exports it next to it and closes it again.
# Both paths must be inside the container: any other folder makes PowerPoint ask "Grant File
# Access", which blocks it (and the user's PowerPoint) behind a dialog. Name-guarded: only the
# presentation named like the staged file is saved/closed; any other open presentation is left
# alone. render.py enforces the timeout (kills this process group) and then closes the copy, quits
# a PowerPoint it started and removes the per-run files.
# Usage: ppt_export_mac.sh <staged.pptx> <staged.pdf> [timeout_s]    prints "ok" on success
in="$1"; pdf="$2"; secs="${3:-60}"
[[ -f "$in" && -n "$pdf" ]] || { echo "usage: $0 <staged.pptx> <staged.pdf> [timeout_s]" >&2; exit 2; }
box="$HOME/Library/Containers/com.microsoft.Powerpoint/Data/"
[[ "$in" == "$box"* && "$pdf" == "$box"* && "$in$pdf" != *..* ]] \
  || { echo "refusing paths outside PowerPoint's container ($box)" >&2; exit 2; }
name="${in:t}"
# POSIX file coercion is required: a plain string path silently fails.
res=$(osascript <<APPLESCRIPT
with timeout of $secs seconds
  tell application "Microsoft PowerPoint"
    try
      open POSIX file "$in"
      set nm to name of active presentation
      if nm is not "$name" then
        try
          close (every presentation whose name is "$name") saving no
        end try
        return "ABORT active=" & nm
      end if
      save active presentation in POSIX file "$pdf" as save as PDF
      close active presentation saving no
    on error errMsg
      try
        close (every presentation whose name is "$name") saving no
      end try
      return "ERROR " & errMsg
    end try
  end tell
end timeout
return "ok"
APPLESCRIPT
)
if [[ "$res" != ok ]]; then
  echo "$res" >&2
  exit 1
fi
echo ok
