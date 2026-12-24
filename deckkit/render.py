"""deck render IN.pptx -o OUTDIR [--engine auto|powerpoint|soffice] [--slides 3,5-7] [--dpi 110]
[--sheet] [--crop "S:x0,y0,x1,y1"]

Writes OUTDIR/<stem>.pdf, OUTDIR/png/<stem>-NN.png (NN = slide number), with --sheet
OUTDIR/sheet.png (+ sheet-2.png ...: contact sheets of up to 12 thumbnails, 4 columns, slide
number stamped in a corner) and with --crop OUTDIR/<stem>-NN-crop.png (a 2x-dpi crop of slide S,
rectangle in inches). Prints the produced paths, one per line. The input is never modified;
--slides renders a copy that keeps only those slides.

Engines: powerpoint (mac: osascript via scripts/ppt_export_mac.sh, Windows: COM via
scripts/ppt_export_win.ps1), soffice (fonts may be substituted; not final evidence), auto =
powerpoint when available, the screen is not locked and the deck passes `deck check`, else soffice
(stderr: `engine: <powerpoint|soffice> (<reason>)`).

PowerPoint lifecycle: the export times out after 60 s (env DECKKIT_PPT_TIMEOUT, seconds); on a
timeout, a repair/alert dialog or any failure the copy is closed, a PowerPoint that render started
is quit (killed if it will not), and the per-run files are removed (container folder and
DECKKIT_PPT_DIR staging). PowerPoint only ever reads and writes inside its own sandbox container
(a per-run subfolder); DECKKIT_PPT_DIR is deckkit's staging/destination folder, copied in and out of
the container. A PowerPoint that was already running keeps running with the user's presentations
untouched.
"""
import argparse
import os
import plistlib
import re
import shutil
import signal
import subprocess
import sys
import tempfile
import time
import uuid
from pathlib import Path

import fitz  # PyMuPDF
from PIL import Image, ImageDraw, ImageFont

from deckkit import check, util

SCRIPTS = Path(__file__).resolve().parent / "scripts"
PPT_TIMEOUT_S = 60  # default PowerPoint export timeout; env DECKKIT_PPT_TIMEOUT overrides
PPT_GRACE_S = 15  # extra time for the script to report its own timeout before it is killed
SOFFICE_TIMEOUT_S = 600
SHEET_COLS, SHEET_PER = 4, 12
THUMB_W = 480
MAC_PPT_APP = Path("/Applications/Microsoft PowerPoint.app")


def log(msg):
    print(msg, file=sys.stderr)


# --------------------------------------------------------------------------
# engine discovery
# --------------------------------------------------------------------------
def find_soffice():
    cands = [shutil.which("soffice"), shutil.which("libreoffice")]
    if util.IS_MAC:
        cands += ["/opt/homebrew/bin/soffice", "/usr/local/bin/soffice",
                  "/Applications/LibreOffice.app/Contents/MacOS/soffice"]
    elif util.IS_WIN:
        for var in ("ProgramFiles", "ProgramFiles(x86)"):
            if os.environ.get(var):
                cands.append(str(Path(os.environ[var]) / "LibreOffice" / "program" / "soffice.exe"))
    for c in cands:
        if c and Path(c).exists():
            return c
    return None


def find_powerpoint_win():
    for var in ("ProgramFiles", "ProgramFiles(x86)"):
        base = os.environ.get(var)
        if base and list(Path(base).glob("Microsoft Office/root/Office*/POWERPNT.EXE")):
            return True
        if base and list(Path(base).glob("Microsoft Office/Office*/POWERPNT.EXE")):
            return True
    return False


def powerpoint_available():
    if util.IS_MAC:
        return MAC_PPT_APP.exists() and shutil.which("osascript") is not None
    if util.IS_WIN:
        return find_powerpoint_win() and (shutil.which("powershell") or shutil.which("pwsh")) is not None
    return False


def screen_locked():
    """Best effort (macOS only): PowerPoint export hangs behind a locked screen."""
    if not util.IS_MAC:
        return False
    try:
        raw = subprocess.run(["ioreg", "-n", "Root", "-d1", "-a"], capture_output=True,
                             timeout=10).stdout
        info = plistlib.loads(raw)
    except Exception:
        return False
    if info.get("IOConsoleLocked"):
        return True
    return any(u.get("CGSSessionScreenIsLocked") for u in info.get("IOConsoleUsers", []))


def pick_engine(requested):
    """(engine, reason); the reason is what `engine: <x> (<reason>)` prints for --engine auto."""
    if requested == "soffice":
        return "soffice", "requested"
    if requested == "powerpoint":
        if not powerpoint_available():
            raise SystemExit("PowerPoint engine not available on this machine")
        return "powerpoint", "requested"
    if not powerpoint_available():
        return "soffice", "PowerPoint is not available on this machine"
    if screen_locked():
        return "soffice", "screen is locked, PowerPoint export would hang"
    return "powerpoint", "PowerPoint is available"


# --------------------------------------------------------------------------
# PDF producers: each returns the path of the PDF it wrote
# --------------------------------------------------------------------------
def export_soffice(src, pdf):
    exe = find_soffice()
    if not exe:
        raise RuntimeError("soffice (LibreOffice) not found on PATH or in the default locations")
    log("note: soffice engine, fonts may be substituted (not final evidence)")
    pdf.parent.mkdir(parents=True, exist_ok=True)
    # separate profile (file:// URI, file:///C:/... on Windows): never attaches to or shows the
    # user's own LibreOffice; kept in the temp dir and reused between runs
    profile = (Path(tempfile.gettempdir()) / "deckkit-soffice-profile").resolve().as_uri()
    r = subprocess.run([exe, "--headless", "--invisible", "--nologo", "--norestore", "--nodefault",
                        f"-env:UserInstallation={profile}", "--convert-to", "pdf",
                        "--outdir", str(pdf.parent), str(src)],
                       capture_output=True, text=True, timeout=SOFFICE_TIMEOUT_S)
    made = pdf.parent / (src.stem + ".pdf")
    if r.returncode != 0 or not made.exists():
        raise RuntimeError(f"soffice failed (rc {r.returncode}): {(r.stderr or r.stdout).strip()[-400:]}")
    if made != pdf:
        shutil.move(str(made), str(pdf))


def ppt_timeout():
    """Seconds PowerPoint may take for one export: DECKKIT_PPT_TIMEOUT or 60."""
    try:
        v = float(os.environ.get("DECKKIT_PPT_TIMEOUT", ""))
    except ValueError:
        return PPT_TIMEOUT_S
    return v if v > 0 else PPT_TIMEOUT_S


PPT_PROC = "Microsoft PowerPoint"


class _defer_signals:
    """While cleanup runs, SIGINT/SIGTERM/SIGHUP only get recorded, so a second signal cannot abort
    the quit/kill steps (the cleanup is bounded by its own timeouts). On exit the previous handlers
    are back and a recorded signal is raised once, unless an interrupt is already propagating (then
    that first exit code stands). Handlers, not pthread_sigmask: children would inherit a mask."""

    SIGS = [s for s in (getattr(signal, n, None) for n in ("SIGINT", "SIGTERM", "SIGHUP")) if s]

    def __enter__(self):
        self.old, self.got = {}, None
        try:
            for s in self.SIGS:
                if signal.getsignal(s) is signal.SIG_IGN:  # ignored by the parent (`&`, nohup): keep it so
                    continue
                self.old[s] = signal.signal(s, self._note)
        except ValueError:  # not the main thread: nothing to defer
            pass
        return self

    def _note(self, signum, frame):
        if self.got is None:
            self.got = signum

    def __exit__(self, *exc):
        for s, h in self.old.items():
            signal.signal(s, h)
        if self.got is not None and not isinstance(sys.exc_info()[1], (SystemExit, KeyboardInterrupt)):
            if self.got == signal.SIGINT:
                raise KeyboardInterrupt
            raise SystemExit(128 + self.got)
        return False


def _pgrep(name):
    r = subprocess.run(["pgrep", "-x", name], capture_output=True, text=True)
    return {int(x) for x in r.stdout.split()}


def _run_group(cmd, timeout, **kw):
    """Run cmd in its own session; on timeout kill the whole process group (osascript included).
    Returns (returncode, stdout, stderr); returncode None on timeout. Any other interruption
    (KeyboardInterrupt, SystemExit from a signal) kills the group too, then propagates."""
    p = subprocess.Popen(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True,
                         start_new_session=True, **kw)
    try:
        out, err = p.communicate(timeout=timeout)
        return p.returncode, out, err
    except BaseException as e:
        try:
            os.killpg(p.pid, signal.SIGKILL)
        except OSError:
            pass
        out, err = p.communicate()
        if isinstance(e, subprocess.TimeoutExpired):
            return None, out, err
        raise


def _ppt_osascript(body, timeout=20):
    """Apple events for the running PowerPoint (never launches it: callers check it runs)."""
    script = f'with timeout of {timeout - 5} seconds\ntell application "{PPT_PROC}"\n{body}\nend tell\nend timeout'
    return _run_group(["osascript", "-e", script], timeout)


_CREATED_DIRS = set()  # DECKKIT_PPT_DIR folders render created itself (removed again when empty)


def _ppt_container():
    """The only folder PowerPoint is ever pointed at: inside its own sandbox container, so macOS
    never asks "Grant File Access" (a pending request would block the user's PowerPoint)."""
    return Path.home() / "Library/Containers/com.microsoft.Powerpoint/Data/tmp/pptx-export"


def _in_container(p):
    return Path(p).resolve().is_relative_to(_ppt_container().resolve())


def _ppt_stage_dir(src, name):
    """DECKKIT_PPT_DIR is deckkit's own staging/destination folder (PowerPoint never sees it):
    copy src there as `name`; returns the folder, or None when the variable is not set."""
    env_dir = os.environ.get("DECKKIT_PPT_DIR")
    if not env_dir:
        return None
    d = Path(env_dir)
    if not d.exists():
        _CREATED_DIRS.add(d)
    d.mkdir(parents=True, exist_ok=True)
    shutil.copyfile(src, d / name)
    return d


def _ppt_unstage(stage, run, stem):
    """Remove everything render put on disk for this run: the per-run container folder (deck, PDF,
    ~$ lock file) and the staged files in DECKKIT_PPT_DIR."""
    if run is not None and _in_container(run):
        shutil.rmtree(run, ignore_errors=True)
    if stage is None:
        return
    try:
        for f in stage.iterdir():
            if stem in f.name:
                f.unlink(missing_ok=True)
        if stage in _CREATED_DIRS:
            _CREATED_DIRS.discard(stage)
            stage.rmdir()  # only succeeds when empty
    except OSError:
        pass


def _ppt_open_copy(name):
    rc, out, _ = _ppt_osascript("return name of every presentation")
    return rc == 0 and name in [n.strip() for n in out.split(",")]


def _ppt_cleanup(name, was_running):
    """Leave PowerPoint as render found it: close our copy; quit it if render started it."""
    if not _pgrep(PPT_PROC):
        return
    _ppt_osascript(f'try\nclose (every presentation whose name is "{name}") saving no\nend try')
    if was_running:
        if _ppt_open_copy(name):
            log(f"warning: PowerPoint still has {name} open (a dialog is probably blocking it); "
                "close that presentation by hand")
        return
    _ppt_osascript("quit saving no")
    end = time.time() + 10
    while time.time() < end and _pgrep(PPT_PROC):
        time.sleep(0.25)
    for sig in (signal.SIGTERM, signal.SIGKILL):  # a dialog can keep it from quitting
        left = _pgrep(PPT_PROC)
        if not left:
            break
        for pid in left:
            try:
                os.kill(pid, sig)
            except OSError:
                pass
        time.sleep(2)


def export_powerpoint_mac(src, pdf):
    pdf.parent.mkdir(parents=True, exist_ok=True)
    stem = f"export_{os.getpid()}_{uuid.uuid4().hex[:8]}"
    name = stem + ".pptx"
    secs = ppt_timeout()
    was_running = bool(_pgrep(PPT_PROC))
    run = _ppt_container() / stem  # unique per run; PowerPoint reads and writes only in here
    stage = None
    launched = False
    try:
        try:
            stage = _ppt_stage_dir(src, name)
            run.mkdir(parents=True)
            shutil.copyfile(src if stage is None else stage / name, run / name)
        except OSError as e:  # e.g. "Operation not permitted": App Data protection
            raise RuntimeError(f"cannot stage the deck in PowerPoint's container ({run}): {e}")
        deck, out_pdf = run / name, run / (stem + ".pdf")
        if not (_in_container(deck) and _in_container(out_pdf)):
            raise RuntimeError("refusing to hand PowerPoint a path outside its container")
        launched = True
        rc, out, err = _run_group(["/bin/zsh", str(SCRIPTS / "ppt_export_mac.sh"), str(deck),
                                   str(out_pdf), str(max(1, int(secs)))], secs + PPT_GRACE_S)
        if rc is None:
            raise RuntimeError(f"PowerPoint export timed out after {secs:g} s "
                               "(a repair or alert dialog?)")
        if rc != 0 or not out_pdf.exists():
            raise RuntimeError(f"PowerPoint export failed (rc {rc}): {err.strip()[-400:]}")
        if stage is not None:  # container -> DECKKIT_PPT_DIR -> destination
            shutil.copyfile(out_pdf, stage / out_pdf.name)
            shutil.move(str(stage / out_pdf.name), str(pdf))
        else:
            shutil.copyfile(out_pdf, pdf)
    finally:
        with _defer_signals():  # a second signal must not skip the PowerPoint quit
            try:
                if launched:
                    _ppt_cleanup(name, was_running)
            finally:
                _ppt_unstage(stage, run, stem)


def _powerpoint_pids():
    r = subprocess.run(["tasklist", "/FI", "IMAGENAME eq POWERPNT.EXE", "/FO", "CSV", "/NH"],
                       capture_output=True, text=True)
    return set(re.findall(r'"POWERPNT\.EXE","(\d+)"', r.stdout))


def export_powerpoint_win(src, pdf):
    shell = shutil.which("powershell") or shutil.which("pwsh")
    pdf.parent.mkdir(parents=True, exist_ok=True)
    before = _powerpoint_pids()
    secs = ppt_timeout()
    work = Path(tempfile.gettempdir()) / f"deckkit-export-{uuid.uuid4().hex}"  # this run's folder
    try:
        r = subprocess.run([shell, "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass",
                            "-File", str(SCRIPTS / "ppt_export_win.ps1"),
                            "-InPath", str(src), "-OutPath", str(pdf), "-WorkDir", str(work)],
                           capture_output=True, text=True, timeout=secs)
    except BaseException as e:  # timeout or an interrupting signal
        with _defer_signals():  # a second signal must not skip the kill and the folder removal
            for pid in _powerpoint_pids() - before:  # only a PowerPoint this run started
                subprocess.run(["taskkill", "/PID", pid, "/F"], capture_output=True)
            # the killed script cannot remove its work dir: delete this run's own folder, nothing else
            shutil.rmtree(work, ignore_errors=True)
        if isinstance(e, subprocess.TimeoutExpired):
            raise RuntimeError(f"PowerPoint export timed out after {secs:g} s")
        raise
    if r.returncode != 0 or not pdf.exists():
        raise RuntimeError(f"PowerPoint export failed (rc {r.returncode}): "
                           f"{(r.stderr or r.stdout).strip()[-400:]}")


def make_pdf(engine, src, pdf):
    if engine == "soffice":
        return export_soffice(src, pdf)
    return export_powerpoint_mac(src, pdf) if util.IS_MAC else export_powerpoint_win(src, pdf)


# --------------------------------------------------------------------------
# slide subset, rasterising, sheets, crops
# --------------------------------------------------------------------------
def subset_copy(src, keep, dst):
    """Copy of src with only the 1-based slides in `keep` (deck order), saved as dst."""
    prs = util.load(src)
    lst = prs.slides._sldIdLst
    for i, sld in reversed(list(enumerate(list(lst), 1))):
        if i not in keep:
            prs.part.drop_rel(sld.rId)
            lst.remove(sld)
    prs.save(str(dst))


def rasterise(pdf, numbers, dpi, png_dir, stem):
    png_dir.mkdir(parents=True, exist_ok=True)
    paths = []
    zoom = dpi / 72.0
    with fitz.open(str(pdf)) as doc:
        if len(doc) != len(numbers):
            log(f"warning: PDF has {len(doc)} pages for {len(numbers)} slides "
                "(hidden slides?); numbering pages in order")
            numbers = (numbers + list(range(max(numbers, default=0) + 1, len(doc) + 1)))[:len(doc)]
        for page, n in zip(doc, numbers):
            out = png_dir / f"{stem}-{n:02d}.png"
            page.get_pixmap(matrix=fitz.Matrix(zoom, zoom)).save(str(out))
            paths.append(out)
    return paths


def _font(size):
    try:
        return ImageFont.load_default(size=size)
    except TypeError:  # Pillow < 10.1
        return ImageFont.load_default()


def contact_sheets(pngs, numbers, outdir):
    out = []
    font = _font(28)
    for k in range(0, len(pngs), SHEET_PER):
        group = list(zip(pngs[k:k + SHEET_PER], numbers[k:k + SHEET_PER]))
        thumbs = []
        for p, n in group:
            with Image.open(p) as im:
                th = im.convert("RGB").resize((THUMB_W, max(1, round(im.height * THUMB_W / im.width))))
            d = ImageDraw.Draw(th)
            label = str(n)
            box = d.textbbox((0, 0), label, font=font)
            w, h = box[2] - box[0] + 14, box[3] - box[1] + 12
            d.rectangle((0, 0, w, h), fill=(0, 0, 0))
            d.text((7 - box[0], 6 - box[1]), label, fill=(255, 255, 255), font=font)
            thumbs.append(th)
        cell_h = max(t.height for t in thumbs)
        pad = 8
        rows = -(-len(thumbs) // SHEET_COLS)
        cols = min(SHEET_COLS, len(thumbs))
        sheet = Image.new("RGB", (cols * (THUMB_W + pad) + pad, rows * (cell_h + pad) + pad),
                          (90, 90, 90))
        for i, th in enumerate(thumbs):
            r, c = divmod(i, SHEET_COLS)
            sheet.paste(th, (pad + c * (THUMB_W + pad), pad + r * (cell_h + pad)))
        name = "sheet.png" if k == 0 else f"sheet-{k // SHEET_PER + 1}.png"
        sheet.save(outdir / name)
        out.append(outdir / name)
    return out


def parse_crop(text):
    m = re.fullmatch(r"\s*(\d+)\s*:\s*([\d.]+)\s*,\s*([\d.]+)\s*,\s*([\d.]+)\s*,\s*([\d.]+)\s*", text)
    if not m:
        raise SystemExit(f"bad --crop {text!r}; expected S:x0,y0,x1,y1 (inches)")
    s = int(m.group(1))
    x0, y0, x1, y1 = (float(m.group(i)) for i in range(2, 6))
    if x1 <= x0 or y1 <= y0:
        raise SystemExit(f"bad --crop {text!r}: x1,y1 must exceed x0,y0")
    return s, (x0, y0, x1, y1)


def crop_slide(pdf, page_index, rect_in, dpi, out):
    with fitz.open(str(pdf)) as doc:
        page = doc[page_index]
        scale = 72.0  # PDF user space: the exported page is the slide size, 72 pt per inch
        x0, y0, x1, y1 = rect_in
        clip = fitz.Rect(x0 * scale, y0 * scale, x1 * scale, y1 * scale) & page.rect
        zoom = 2 * dpi / 72.0
        page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), clip=clip).save(str(out))


# --------------------------------------------------------------------------
def _terminate(signum, frame):
    raise SystemExit(128 + signum)  # unwinds the `finally` blocks that quit PowerPoint and clean up


def main(argv=None):
    """Run render with SIGTERM/SIGHUP turned into SystemExit so cleanup always runs."""
    sigs = [s for s in (getattr(signal, "SIGTERM", None), getattr(signal, "SIGHUP", None)) if s]
    old = {}
    try:
        for s in sigs:
            if signal.getsignal(s) is signal.SIG_IGN:  # nohup / ignored by the parent: keep it so
                continue
            old[s] = signal.signal(s, _terminate)
    except ValueError:  # not the main thread: leave the handlers alone
        pass
    try:
        return _main(argv)
    finally:
        for s, h in old.items():
            signal.signal(s, h)


def _main(argv=None):
    ap = argparse.ArgumentParser(prog="deck render", description=__doc__.split("\n\n")[0])
    ap.add_argument("input", help="pptx to render (never modified)")
    ap.add_argument("-o", "--outdir", required=True)
    ap.add_argument("--engine", choices=["auto", "powerpoint", "soffice"], default="auto")
    ap.add_argument("--slides", help='only these slides, e.g. "3,5-7"')
    ap.add_argument("--dpi", type=int, default=110)
    ap.add_argument("--sheet", action="store_true", help="also write contact sheet(s)")
    ap.add_argument("--crop", action="append", metavar="S:x0,y0,x1,y1",
                    help="zoomed crop (inches) of slide S at 2x dpi; repeatable")
    a = ap.parse_args(argv)

    src = Path(a.input)
    if not src.is_file():
        log(f"not found: {src}")
        return 2
    outdir = Path(a.outdir).resolve()
    n_slides = len(util.load(src).slides)
    numbers = util.parse_slide_list(a.slides, n_slides)
    numbers = sorted(set(numbers))
    crops = [parse_crop(c) for c in a.crop or []]
    for s, _ in crops:
        if s not in numbers:
            log(f"--crop slide {s} is not among the rendered slides {numbers}")
            return 2
    outdir.mkdir(parents=True, exist_ok=True)
    stem = src.stem
    pdf = outdir / f"{stem}.pdf"

    engine, reason = pick_engine(a.engine)
    with tempfile.TemporaryDirectory(prefix="deckkit-render-") as tmp:
        work = src
        if len(numbers) != n_slides:
            work = Path(tmp) / src.name
            subset_copy(src, set(numbers), work)
        if engine == "powerpoint":  # a deck that fails the package check never reaches PowerPoint
            bad = check.check_package(work)
            if bad:
                why = "; ".join(f"{f['code']}: {f['msg']}" for f in bad[:3])
                if a.engine == "powerpoint":
                    log(f"refusing to open the deck in PowerPoint: it fails `deck check` ({why})")
                    return 1
                engine, reason = "soffice", f"deck fails `deck check`, not sent to PowerPoint: {why}"
        if a.engine == "auto":
            log(f"engine: {engine} ({reason})")
        try:
            make_pdf(engine, work, pdf)
        except (RuntimeError, subprocess.TimeoutExpired) as e:
            if a.engine != "auto" or engine == "soffice":
                log(str(e))
                return 1
            log(f"engine: soffice (PowerPoint export failed: {e})")
            try:
                make_pdf("soffice", work, pdf)
            except (RuntimeError, subprocess.TimeoutExpired) as e2:
                log(str(e2))
                return 1

    pngs = rasterise(pdf, numbers, a.dpi, outdir / "png", stem)
    produced = [pdf, *pngs]
    if a.sheet:
        produced += contact_sheets(pngs, numbers, outdir)
    for s, rect in crops:
        out = outdir / f"{stem}-{s:02d}-crop.png"
        crop_slide(pdf, numbers.index(s), rect, a.dpi, out)
        produced.append(out)
    for p in produced:
        print(p)
    return 0


if __name__ == "__main__":
    sys.exit(main())
