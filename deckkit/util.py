"""Shared helpers. This is the ONLY cross-module interface; see DESIGN.md § Shared helpers."""
import hashlib
import shutil
import struct
import sys
import zipfile
import zlib
from pathlib import Path

import yaml
from pptx import Presentation

EMU_PER_IN = 914400
EMU_PER_PT = 12700
NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}
IS_MAC = sys.platform == "darwin"
IS_WIN = sys.platform.startswith("win")


def emu_to_in(v):
    return round((v or 0) / EMU_PER_IN, 2)


def md5(path):
    return hashlib.md5(Path(path).read_bytes()).hexdigest()


class DeckError(SystemExit):
    """Expected failure with a one-line message; `.code` is the exit code (1 error, 2 usage/input).
    deckkit.cli.main prints the message; a SystemExit subclass so callers that already catch
    SystemExit(message) keep working."""

    def __init__(self, message, code=1):
        super().__init__(code)
        self.message = message


MiB = 1 << 20
CFB_MAGIC = bytes.fromhex("D0CF11E0A1B11AE1")
LIMIT_TOTAL = 512 * MiB      # all members uncompressed
LIMIT_MEMBER = 256 * MiB     # any one member
LIMIT_MEMBERS = 10_000       # number of members
LIMIT_RATIO = 200            # uncompressed:compressed, only checked on members > RATIO_MIN_SIZE
RATIO_MIN_SIZE = 10 * MiB


def check_zip_limits(infos, name="input"):
    """Zip-bomb guard on ZipInfo records (central directory sizes), before anything is read."""
    if len(infos) > LIMIT_MEMBERS:
        raise DeckError(f"{name}: {len(infos)} zip members (limit {LIMIT_MEMBERS}); refusing", 2)
    total = 0
    for i in infos:
        total += i.file_size
        if i.file_size > LIMIT_MEMBER:
            raise DeckError(f"{name}: member {i.filename} is {i.file_size // MiB} MiB uncompressed "
                            f"(limit {LIMIT_MEMBER // MiB} MiB); refusing", 2)
        if i.file_size > RATIO_MIN_SIZE and i.file_size > LIMIT_RATIO * max(i.compress_size, 1):
            raise DeckError(f"{name}: member {i.filename} compresses more than {LIMIT_RATIO}:1 "
                            f"(zip bomb?); refusing", 2)
    if total > LIMIT_TOTAL:
        raise DeckError(f"{name}: {total // MiB} MiB uncompressed in total "
                        f"(limit {LIMIT_TOTAL // MiB} MiB); refusing", 2)


CHUNK = 1 << 20


def _inflate_pieces(f, i, name):
    """Yield the length of each piece (<= 1 MiB) member `i` really inflates to, reading the raw
    bytes at its local header; nothing is kept, so memory stays flat whatever the data does."""
    f.seek(i.header_offset)
    head = f.read(30)
    if len(head) < 30 or head[:4] != b"PK\x03\x04":
        raise DeckError(f"{name}: bad local header for {i.filename} (corrupt zip)", 2)
    nlen, elen = struct.unpack("<HH", head[26:30])
    f.seek(i.header_offset + 30 + nlen + elen)
    left = i.compress_size
    dec = zlib.decompressobj(-15) if i.compress_type == zipfile.ZIP_DEFLATED else None
    while left > 0 and not (dec is not None and dec.eof):
        data = f.read(min(left, CHUNK))
        if not data:
            return
        left -= len(data)
        if dec is None:
            yield len(data)
            continue
        while True:
            try:
                out = dec.decompress(data, CHUNK)
            except zlib.error as e:
                raise DeckError(f"{name}: member {i.filename} is corrupt ({e})", 2) from None
            yield len(out)
            data = dec.unconsumed_tail
            if len(out) < CHUNK and not data:
                break


def _inflated_sizes(f, infos, name):
    """Stream-inflate every member and enforce the limits on the sizes actually produced, not on
    the ones the central directory / local header claim: a lying header would otherwise slip past
    check_zip_limits and the first z.read() would inflate the real data into memory. Raises
    DeckError(exit 2); a member whose real size differs from the declared one is a corrupt zip."""
    total = 0
    for i in infos:
        if i.flag_bits & 0x1 or i.filename.endswith("/"):
            continue  # encrypted: unreadable anyway (python-pptx fails later); directory entry
        if i.compress_type not in (zipfile.ZIP_STORED, zipfile.ZIP_DEFLATED):
            raise DeckError(f"{name}: member {i.filename} uses compression method "
                            f"{i.compress_type}; only stored/deflate are allowed in a .pptx", 2)
        size = 0
        for n in _inflate_pieces(f, i, name):
            size += n
            total += n
            if size > LIMIT_MEMBER:
                raise DeckError(f"{name}: member {i.filename} inflates to more than "
                                f"{LIMIT_MEMBER // MiB} MiB (the zip header claims "
                                f"{i.file_size} bytes); refusing", 2)
            if total > LIMIT_TOTAL:
                raise DeckError(f"{name}: more than {LIMIT_TOTAL // MiB} MiB uncompressed in "
                                f"total; refusing", 2)
            if size > RATIO_MIN_SIZE and size > LIMIT_RATIO * max(i.compress_size, 1):
                raise DeckError(f"{name}: member {i.filename} compresses more than "
                                f"{LIMIT_RATIO}:1 (zip bomb?); refusing", 2)
        if size != i.file_size:
            raise DeckError(f"{name}: member {i.filename} inflates to {size} bytes but the zip "
                            f"header says {i.file_size} (corrupt zip); refusing", 2)


def open_zip(path):
    """The one input gate: path -> open zipfile.ZipFile of a plausible pptx, or DeckError.
    Order: exists, CFB signature (encrypted / legacy .ppt), zip structure, zip limits from the
    central directory, then the same limits on the really inflated sizes (streamed)."""
    path = Path(path)
    if not path.is_file():
        raise DeckError(f"{path}: file not found", 2)
    try:
        with open(path, "rb") as f:
            head = f.read(8)
    except OSError as e:
        raise DeckError(f"{path}: cannot read: {e.strerror or e}", 1) from None
    if head == CFB_MAGIC:
        raise DeckError(f"{path}: encrypted or legacy .ppt file (OLE/CFB container), not an "
                        f"OOXML .pptx; save an unencrypted .pptx first", 2)
    try:
        z = zipfile.ZipFile(path)
    except (zipfile.BadZipFile, EOFError, ValueError, OSError) as e:
        raise DeckError(f"{path}: not a valid .pptx (bad or truncated zip: {e})", 2) from None
    try:
        check_zip_limits(z.infolist(), str(path))
        with open(path, "rb") as f:
            _inflated_sizes(f, z.infolist(), str(path))
    except BaseException:
        z.close()
        raise
    return z


def load(path):
    """Open a .pptx with python-pptx after the input gate; any failure is a one-line DeckError."""
    open_zip(path).close()
    try:
        return Presentation(str(path))
    except SystemExit:
        raise
    except Exception as e:  # noqa: BLE001 - python-pptx/lxml raise many types on broken packages
        what = str(e).splitlines()[0] if str(e) else ""
        raise DeckError(f"{path}: cannot read as a pptx ({type(e).__name__}: {what})", 1) from None


def load_yaml(path, what="spec"):
    """Read a YAML file (the spec / plan): any failure is a one-line DeckError (exit 1)."""
    try:
        return yaml.safe_load(Path(path).read_text(encoding="utf-8"))
    except OSError as e:
        raise DeckError(f"cannot read {what} {path}: {e.strerror or e}", 1) from None
    except UnicodeDecodeError:
        raise DeckError(f"{what} {path}: not UTF-8 text", 1) from None
    except yaml.YAMLError as e:
        mark = getattr(e, "problem_mark", None)
        where = f" (line {mark.line + 1}, column {mark.column + 1})" if mark else ""
        why = getattr(e, "problem", None) or str(e).splitlines()[0]
        raise DeckError(f"{what} {path}: invalid YAML{where}: {why}", 1) from None


def parse_slide_list(text, n):
    """'3,5-7' -> [3,5,6,7] (1-based, validated against n slides). None/'' -> all."""
    if not text:
        return list(range(1, n + 1))
    out = []
    for part in str(text).split(","):
        part = part.strip()
        if "-" in part:
            a, b = part.split("-", 1)
            out.extend(range(int(a), int(b) + 1))
        elif part:
            out.append(int(part))
    bad = [i for i in out if not 1 <= i <= n]
    if bad:
        raise SystemExit(f"slide numbers out of range 1..{n}: {bad}")
    return out


def slide_title(slide):
    t = slide.shapes.title
    if t is not None and t.has_text_frame and t.text_frame.text.strip():
        return t.text_frame.text.strip().splitlines()[0]
    return ""


def resolve_slide(prs, ref):
    """ref: int (1-based) or {"title": substring}. Returns (index1, slide)."""
    slides = list(prs.slides)
    if isinstance(ref, int):
        if not 1 <= ref <= len(slides):
            raise SystemExit(f"slide {ref} out of range 1..{len(slides)}")
        return ref, slides[ref - 1]
    if isinstance(ref, dict) and "title" in ref:
        hits = [(i, s) for i, s in enumerate(slides, 1) if ref["title"].lower() in slide_title(s).lower()]
        if len(hits) != 1:
            raise SystemExit(f"slide title {ref['title']!r} matched {len(hits)} slides")
        return hits[0]
    raise SystemExit(f"bad slide ref {ref!r}")


def resolve_shape(slide, ref):
    """ref: int shape id, 'title', or shape name (exact). Raises on 0 or >1 matches."""
    if ref == "title":
        if slide.shapes.title is None:
            raise SystemExit("slide has no title placeholder")
        return slide.shapes.title
    if isinstance(ref, int):
        hits = [s for s in slide.shapes if s.shape_id == ref]
    else:
        hits = [s for s in slide.shapes if s.name == ref]
    if len(hits) != 1:
        raise SystemExit(f"shape {ref!r} matched {len(hits)} shapes")
    return hits[0]


def safe_copy(src, dst):
    """Copy refusing to overwrite src with itself."""
    src, dst = Path(src).resolve(), Path(dst).resolve()
    if src == dst:
        raise SystemExit("refusing to copy a file onto itself")
    dst.parent.mkdir(parents=True, exist_ok=True)
    shutil.copyfile(src, dst)
    return dst
