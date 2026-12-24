"""Hardening: hostile / odd input H5-H8 (.handoffs/HARDEN-draft.md)."""
import os
import stat
import sys
import zipfile
from pathlib import Path

import pytest
from lxml import etree
from pptx import Presentation
from pptx.util import Inches

from conftest import (NS, add_basic_slide, build_basic_deck, build_picture_deck,
                      check_package, make_png, md5_file, new_prs, snapshot,
                      write_spec, write_yaml)
from test_harden_common import (EXC, RT_IMAGE, RT_OLE, RT_VIDEO, TRACEBACK, add_rel,
                                assert_clean_exit, cli_proc, rewrite_zip, seeded_bytes)
from test_harden_common import cli  # noqa: F401 - pytest fixture

MiB = 1 << 20
CFB_MAGIC = bytes.fromhex("D0CF11E0A1B11AE1")
CFB_MSG = "encrypted or legacy .ppt"
RSS_LIMIT = 300 * MiB


# --------------------------------------------------------------------------- corpus builders

def entity_bomb_deck(path, tmp_path):
    """Valid deck whose slide1.xml declares a billion-laughs entity chain and uses it."""
    base = build_basic_deck(tmp_path / "eb_base.pptx", n=2)
    with zipfile.ZipFile(base) as z:
        xml = z.read("ppt/slides/slide1.xml").decode("utf-8")
    ents = ['<!ENTITY lol0 "lollollollollollollollollollol">'] + [
        f'<!ENTITY lol{i} "{("&lol%d;" % (i - 1)) * 10}">' for i in range(1, 10)]
    decl, body = xml.split("?>", 1)
    bomb = f'{decl}?><!DOCTYPE p:sld [{"".join(ents)}]>{body}'
    bomb = bomb.replace("title1word", "&lol9;", 1)
    return rewrite_zip(base, path, replace={"ppt/slides/slide1.xml": bomb.encode("utf-8")})


SLIDE1_RELS = "ppt/slides/_rels/slide1.xml.rels"
PNG_DEFAULT = b'<Default Extension="png" ContentType="image/png"/>'


def zip_with_members(base, path, big, kind="zeros", level=9, referenced=True):
    """base deck + big members [(name, size)] streamed into the zip. referenced: slide1 rels point
    at them (python-pptx loads every rel-reachable part on open). kind: zeros (deflate ~1000:1 at
    level 9) or rep16k (a random 16 KiB block repeated: ~60:1 at level 1)."""
    with zipfile.ZipFile(base) as z:
        rels, ct = z.read(SLIDE1_RELS), z.read("[Content_Types].xml")
    replace = {}
    if PNG_DEFAULT not in ct:
        replace["[Content_Types].xml"] = ct.replace(b"<Default ", PNG_DEFAULT + b"<Default ", 1)
    if referenced:
        for i, (member, _) in enumerate(big):
            rels = add_rel(rels, f"rId7{i}", RT_IMAGE, "../" + member.split("ppt/", 1)[1])
        replace[SLIDE1_RELS] = rels
    rewrite_zip(base, path, replace=replace)
    chunk = bytes(MiB) if kind == "zeros" else seeded_bytes(16 * 1024, 7) * 64
    with zipfile.ZipFile(path, "a", zipfile.ZIP_DEFLATED, compresslevel=level) as z:
        for member, size in big:
            with z.open(member, "w", force_zip64=True) as f:
                left = size
                while left > 0:
                    f.write(chunk[:min(len(chunk), left)])
                    left -= len(chunk)
    return Path(path)


def many_members_deck(base, path, total):
    rewrite_zip(base, path)
    with zipfile.ZipFile(path) as z:
        have = len(z.namelist())
    with zipfile.ZipFile(path, "a", zipfile.ZIP_DEFLATED) as z:
        for i in range(total - have):
            z.writestr(f"customXml/TEST_MOCK_pad/item{i:05d}.xml", b"<a/>")
    return Path(path)


@pytest.fixture(scope="module")
def corpus(tmp_path_factory):
    d = tmp_path_factory.mktemp("h5_corpus")
    png = make_png(d / "pic.png", 300, 200)
    valid = build_basic_deck(d / "valid.pptx", n=3)
    data = valid.read_bytes()
    items = {
        "valid": valid,
        "valid_picture": build_picture_deck(d / "valid_picture.pptx", png),
        "truncated_zip": d / "truncated.pptx",
        "random_bytes": d / "random.pptx",
        "empty_file": d / "empty.pptx",
        "cfb_ole": d / "cfb.pptx",
        "cfb_ole_ppt_ext": d / "legacy.ppt",
        "zip_not_pptx": d / "notpptx.pptx",
        "entity_bomb": entity_bomb_deck(d / "entity_bomb.pptx", d),
        "zip_bomb": zip_with_members(valid, d / "zip_bomb.pptx",
                                     [("ppt/media/TEST_MOCK_bomb.png", 300 * MiB)]),
        "missing_file": d / "TEST_MOCK_does_not_exist.pptx",
    }
    items["truncated_zip"].write_bytes(data[: len(data) // 2])
    items["random_bytes"].write_bytes(seeded_bytes(8192, 1234))
    items["empty_file"].write_bytes(b"")
    cfb = CFB_MAGIC + bytes(512 - 8) + seeded_bytes(4096, 99)
    items["cfb_ole"].write_bytes(cfb)
    items["cfb_ole_ppt_ext"].write_bytes(cfb)
    with zipfile.ZipFile(items["zip_not_pptx"], "w") as z:
        z.writestr("hello.txt", "TEST_MOCK not a presentation")
    return items


SUBPROCESS_INPUTS = {"zip_bomb", "entity_bomb"}  # isolate memory/CPU blow-ups from pytest
COMMANDS = ["extract", "apply", "apply_import", "lint", "render", "animate", "push", "diff", "md5"]
PARSING_COMMANDS = ["extract", "apply", "apply_import", "lint", "render", "animate", "diff"]


def _argv(cmd, tmp_path, x):
    out = tmp_path / "out"
    out.mkdir(exist_ok=True)
    valid = build_basic_deck(tmp_path / "TEST_MOCK_other.pptx", n=2)
    if cmd == "extract":
        return ["extract", x, "-o", out / "deck.md", "--json", out / "deck.json"]
    if cmd == "apply":
        spec = write_spec(tmp_path / "spec.yaml",
                          [{"op": "set_text", "slide": 1, "shape": "title", "text": "Changed"}])
        return ["apply", x, spec, "-o", out / "o.pptx"]
    if cmd == "apply_import":
        spec = write_spec(tmp_path / "spec.yaml",
                          [{"op": "import", "from": str(x), "slides": "1", "at": 1}])
        return ["apply", valid, spec, "-o", out / "o.pptx"]
    if cmd == "lint":
        return ["lint", x, "--json"]
    if cmd == "render":
        return ["render", x, "-o", out / "r", "--engine", "soffice"]
    if cmd == "animate":
        plan = write_yaml(tmp_path / "plan.yaml", {"slides": {1: {"builds": [{"shapes": [2]}]}}})
        return ["animate", x, plan, "-o", out / "o.pptx"]
    if cmd == "push":
        return ["push", x, valid, "--expect-md5", md5_file(valid), "--backup-dir", tmp_path / "bk",
                "--settle", "0"]
    if cmd == "diff":
        return ["diff", x, valid]
    if cmd == "md5":
        return ["md5", x]
    raise KeyError(cmd)


def _run(cli, argv, name):
    if name in SUBPROCESS_INPUTS:
        r, _ = cli_proc(*argv, timeout=180)
        return r
    return cli(*argv)


def _cmd_param(cmd):
    marks = [pytest.mark.soffice] if cmd == "render" else []
    return pytest.param(cmd, marks=marks, id=cmd)


CORPUS_NAMES = ["valid", "valid_picture", "truncated_zip", "random_bytes", "empty_file", "cfb_ole",
                "cfb_ole_ppt_ext", "zip_not_pptx", "entity_bomb", "zip_bomb", "missing_file"]


@pytest.mark.parametrize("name", CORPUS_NAMES)
@pytest.mark.parametrize("cmd", [_cmd_param(c) for c in COMMANDS])
def test_H5_no_traceback_on_any_input(cli, corpus, tmp_path, cmd, name):
    """H5: every command x corpus input: exit in {0,1,2}, no traceback, input bytes unchanged (G1)."""
    x = corpus[name]
    before = md5_file(x) if x.exists() else None
    r = _run(cli, _argv(cmd, tmp_path, x), name)
    assert r.rc != EXC, r.err[-2000:]
    assert_clean_exit(r)
    if before is not None:
        assert md5_file(x) == before, "input modified"
    else:
        assert not x.exists()


@pytest.mark.parametrize("name", ["cfb_ole", "cfb_ole_ppt_ext"])
@pytest.mark.parametrize("cmd", [_cmd_param(c) for c in PARSING_COMMANDS])
def test_H5_cfb_input_named_encrypted_or_legacy(cli, corpus, tmp_path, cmd, name):
    """H5: a CFB/OLE file (encrypted pptx or legacy .ppt) is reported as such, not 'Package not found'."""
    r = _run(cli, _argv(cmd, tmp_path, corpus[name]), name)
    assert_clean_exit(r, allowed=(1, 2))
    assert CFB_MSG in r.err.lower(), r.err[-1000:]
    assert "package not found" not in r.err.lower(), r.err[-1000:]


def test_H5_valid_deck_still_works(cli, corpus, tmp_path):
    """H5 (control): the valid corpus deck extracts with exit 0."""
    r = cli(*_argv("extract", tmp_path, corpus["valid"]))
    assert r.rc == 0, r


# --------------------------------------------------------------------------- H6 zip limits

@pytest.fixture(scope="module")
def bombs(tmp_path_factory):
    d = tmp_path_factory.mktemp("h6_bombs")
    base = build_basic_deck(d / "base.pptx", n=2)
    return {
        "base": base,
        # total > 512 MB; each member 200 MiB (< 256), ratio ~60:1 (< 200:1)
        "total_over_512mb": zip_with_members(
            base, d / "total.pptx", [(f"ppt/media/TEST_MOCK_part{i}.png", 200 * MiB) for i in range(3)],
            kind="rep16k", level=1),
        # one member > 256 MB, ratio ~60:1
        "member_over_256mb": zip_with_members(base, d / "member.pptx",
                                              [("ppt/media/TEST_MOCK_big.png", 270 * MiB)],
                                              kind="rep16k", level=1),
        # > 10 000 members, all tiny
        "over_10000_members": many_members_deck(base, d / "members.pptx", 10_050),
        # 20 MiB of zeros: ratio ~1000:1 on a member > 10 MB
        "ratio_over_200": zip_with_members(base, d / "ratio.pptx",
                                           [("ppt/media/TEST_MOCK_zeros.png", 20 * MiB)]),
        # 300 MiB of zeros (the classic bomb: breaks member size and ratio)
        "zero_bomb_300mb": zip_with_members(base, d / "bomb300.pptx",
                                            [("ppt/media/TEST_MOCK_bomb.png", 300 * MiB)]),
    }


def _ratio_ok(path, member, lo, hi):
    with zipfile.ZipFile(path) as z:
        i = z.getinfo(member)
        return lo <= i.file_size / i.compress_size <= hi


def test_H6_fixtures_violate_exactly_the_intended_limit(bombs):
    """H6 (fixture sanity): each bomb trips its own limit; the size ones stay under 200:1."""
    def stats(p):
        with zipfile.ZipFile(p) as z:
            infos = z.infolist()
        return (sum(i.file_size for i in infos), max(i.file_size for i in infos), len(infos))
    tot, big, n = stats(bombs["total_over_512mb"])
    assert tot > 512 * MiB and big <= 256 * MiB and n < 10_000
    assert _ratio_ok(bombs["total_over_512mb"], "ppt/media/TEST_MOCK_part0.png", 2, 200)
    tot, big, n = stats(bombs["member_over_256mb"])
    assert big > 256 * MiB and tot <= 512 * MiB
    assert _ratio_ok(bombs["member_over_256mb"], "ppt/media/TEST_MOCK_big.png", 2, 200)
    tot, big, n = stats(bombs["over_10000_members"])
    assert n > 10_000 and tot < 10 * MiB
    tot, big, n = stats(bombs["ratio_over_200"])
    assert 10 * MiB < big <= 256 * MiB
    assert _ratio_ok(bombs["ratio_over_200"], "ppt/media/TEST_MOCK_zeros.png", 201, 10**6)


H6_COMMANDS = ["extract", "apply", "apply_import", "lint", "render", "animate", "diff"]


@pytest.mark.parametrize("bomb", ["total_over_512mb", "member_over_256mb", "over_10000_members",
                                  "ratio_over_200", "zero_bomb_300mb"])
@pytest.mark.parametrize("cmd", [_cmd_param(c) for c in H6_COMMANDS])
def test_H6_zip_limits_refused_before_parsing(bombs, tmp_path, cmd, bomb):
    """H6: over-limit zip input -> exit 2, no output written, peak RSS < 300 MB, no traceback."""
    x = bombs[bomb]
    before = md5_file(x)
    argv = _argv(cmd, tmp_path, x)
    r, rss = cli_proc(*argv, timeout=120)
    assert r.rc == 2, r
    assert TRACEBACK not in r.err, r.err[-2000:]
    assert rss < RSS_LIMIT, f"peak RSS {rss / MiB:.0f} MiB"
    assert not any((tmp_path / "out").rglob("*.pptx")), "an output deck was written"
    assert not any((tmp_path / "out").rglob("*.pdf")), "a render was produced"
    assert md5_file(x) == before


@pytest.fixture(scope="module")
def near_limits(tmp_path_factory):
    d = tmp_path_factory.mktemp("h6_near")
    base = build_basic_deck(d / "base.pptx", n=2)
    p = zip_with_members(base, d / "two240.pptx", [("ppt/media/TEST_MOCK_a.png", 240 * MiB),
                                                    ("ppt/media/TEST_MOCK_b.png", 240 * MiB)],
                         kind="rep16k", level=1, referenced=False)
    return {
        "two_members_240mb_total_480mb": p,
        "exactly_10000_members": many_members_deck(base, d / "m10000.pptx", 10_000),
        "zeros_9mb_ratio_high_but_small": zip_with_members(
            base, d / "z9.pptx", [("ppt/media/TEST_MOCK_z.png", 9 * MiB)]),
        "rep16k_12mb_ratio_60": zip_with_members(
            base, d / "r12.pptx", [("ppt/media/TEST_MOCK_r.png", 12 * MiB)], kind="rep16k",
            level=1),
    }


@pytest.mark.parametrize("name", ["two_members_240mb_total_480mb", "exactly_10000_members",
                                  "zeros_9mb_ratio_high_but_small", "rep16k_12mb_ratio_60"])
def test_H6_inputs_within_limits_accepted(near_limits, tmp_path, name):
    """H6 (boundary): inputs just inside every limit are not refused (extract exits 0)."""
    r, _ = cli_proc("extract", near_limits[name], "-o", tmp_path / "deck.md", timeout=120)
    assert r.rc == 0, r
    assert (tmp_path / "deck.md").exists()


# --------------------------------------------------------------------------- H7 linked parts

LINK_PIC = "file:///TEST_MOCK/linked.png"
LINK_VIDEO = "file:///TEST_MOCK/clip.mp4"
LINK_OLE = "file:///TEST_MOCK/book.xlsx"


def linked_deck(path, png):
    """3 basic slides; slide 2: linked picture 'LinkedPic' (r:link only), picture 'LinkedVideo'
    with an a:videoFile r:link, graphicFrame 'LinkedOle' (p:oleObj r:id external + p:link)."""
    prs = new_prs()
    for k in range(1, 4):
        add_basic_slide(prs, k)
    s = prs.slides[1]
    a, r = NS["a"], NS["r"]

    pic = s.shapes.add_picture(str(png), Inches(6.5), Inches(1.0), width=Inches(2.0))
    pic.name = "LinkedPic"
    blip = pic._element.blipFill.find(f"{{{a}}}blip")
    embed = blip.get(f"{{{r}}}embed")
    del blip.attrib[f"{{{r}}}embed"]
    s.part.drop_rel(embed)
    blip.set(f"{{{r}}}link", s.part.relate_to(LINK_PIC, RT_IMAGE, is_external=True))

    vid = s.shapes.add_picture(str(png), Inches(6.5), Inches(3.0), width=Inches(2.0))
    vid.name = "LinkedVideo"
    vrid = s.part.relate_to(LINK_VIDEO, RT_VIDEO, is_external=True)
    nvpr = vid._element.find(f".//{{{NS['p']}}}nvPr")
    nvpr.append(etree.fromstring(f'<a:videoFile xmlns:a="{a}" xmlns:r="{r}" r:link="{vrid}"/>'))

    _, img_rid = s.part.get_or_add_image_part(str(png))
    orid = s.part.relate_to(LINK_OLE, RT_OLE, is_external=True)
    emu = 914400
    frame = etree.fromstring(
        f'<p:graphicFrame xmlns:p="{NS["p"]}" xmlns:a="{a}" xmlns:r="{r}">'
        f'<p:nvGraphicFramePr><p:cNvPr id="90" name="LinkedOle"/><p:cNvGraphicFramePr>'
        f'<a:graphicFrameLocks noChangeAspect="1"/></p:cNvGraphicFramePr><p:nvPr/>'
        f'</p:nvGraphicFramePr><p:xfrm><a:off x="{emu}" y="{5 * emu}"/>'
        f'<a:ext cx="{2 * emu}" cy="{emu}"/></p:xfrm><a:graphic>'
        f'<a:graphicData uri="http://schemas.openxmlformats.org/presentationml/2006/ole">'
        f'<p:oleObj name="Worksheet" r:id="{orid}" imgW="1828800" imgH="914400" '
        f'progId="Excel.Sheet.12"><p:link updateAutomatic="1"/><p:pic><p:nvPicPr>'
        f'<p:cNvPr id="0" name=""/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill>'
        f'<a:blip r:embed="{img_rid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
        f'<p:spPr><a:xfrm><a:off x="{emu}" y="{5 * emu}"/><a:ext cx="{2 * emu}" cy="{emu}"/>'
        f'</a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>'
        f'</p:oleObj></a:graphicData></a:graphic></p:graphicFrame>')
    s.shapes._spTree.append(frame)
    prs.save(str(path))
    check_package(path)
    return Path(path)


def external_refs(path, slide_idx):
    """{shape name: (rel type, target)} for the shapes' external r:link / r:id refs on a slide."""
    prs = Presentation(str(path))
    slide = prs.slides[slide_idx]
    rels = {rid: rel for rid, rel in slide.part.rels.items()}
    out = {}
    for name in ("LinkedPic", "LinkedVideo", "LinkedOle"):
        el = next(e for e in slide.shapes._spTree.iter(f"{{{NS['p']}}}cNvPr")
                  if e.get("name") == name).getparent().getparent()
        for sub in el.iter():
            for attr in (f"{{{NS['r']}}}link", f"{{{NS['r']}}}id"):
                rid = sub.get(attr)
                if rid and rels[rid].is_external:
                    out[name] = (rels[rid].reltype, rels[rid].target_ref)
    return out


def _member_names(path):
    with zipfile.ZipFile(path) as z:
        return z.namelist()


@pytest.fixture
def linked(tmp_path):
    png = make_png(tmp_path / "poster.png", 300, 200)
    return linked_deck(tmp_path / "linked.pptx", png)


def test_H7_fixture_has_external_refs(linked):
    """H7 (fixture sanity): the three linked shapes resolve to external rels."""
    assert external_refs(linked, 1) == {"LinkedPic": (RT_IMAGE, LINK_PIC),
                                        "LinkedVideo": (RT_VIDEO, LINK_VIDEO),
                                        "LinkedOle": (RT_OLE, LINK_OLE)}


def test_H7_duplicate_keeps_external_rels(cli, tmp_path, linked):
    """H7: duplicate keeps every external rel unchanged and copies no part for it."""
    out = tmp_path / "out.pptx"
    r = cli("apply", linked, write_spec(tmp_path / "s.yaml", [{"op": "duplicate", "slide": 2}]),
            "-o", out)
    assert_clean_exit(r, allowed=(0,))
    check_package(out)
    assert len(Presentation(str(out)).slides) == 4
    copy_idx = [s.shapes.title.text for s in Presentation(str(out)).slides].index(
        "Slide 2 title2word", 2)
    assert external_refs(out, copy_idx) == external_refs(linked, 1)
    assert not [n for n in _member_names(out) if "TEST_MOCK" in n]


def test_H7_import_keeps_external_rels(cli, tmp_path, linked):
    """H7: import keeps every external rel unchanged and copies no part for it."""
    dst = build_basic_deck(tmp_path / "dst.pptx", n=2)
    out = tmp_path / "out.pptx"
    r = cli("apply", dst, write_spec(tmp_path / "s.yaml", [
        {"op": "import", "from": str(linked), "slides": "2", "at": 1}]), "-o", out)
    assert_clean_exit(r, allowed=(0,))
    check_package(out)
    idx = [s.shapes.title.text for s in Presentation(str(out)).slides].index("Slide 2 title2word")
    assert external_refs(out, idx) == external_refs(linked, 1)
    assert not [n for n in _member_names(out) if "TEST_MOCK" in n]


def test_H7_image_replace_on_linked_picture_refused(cli, tmp_path, linked):
    """H7: image replace on a linked picture is refused with a message (nonzero, no output)."""
    new = make_png(tmp_path / "new.png", 300, 200, (10, 200, 10))
    outdir = tmp_path / "o"
    outdir.mkdir()
    r = cli("apply", linked, write_spec(tmp_path / "s.yaml", [
        {"op": "image", "slide": 2, "shape": "LinkedPic", "path": str(new)}]),
        "-o", outdir / "out.pptx")
    assert_clean_exit(r, allowed=(1, 2))
    assert "link" in r.err.lower(), r.err
    assert list(outdir.iterdir()) == []


# --------------------------------------------------------------------------- H8 unwritable targets

needs_unix_perms = pytest.mark.skipif(
    sys.platform.startswith("win") or (hasattr(os, "geteuid") and os.geteuid() == 0),
    reason="POSIX permission semantics needed (and not root)")
needs_uchg = pytest.mark.skipif(not (hasattr(os, "chflags") and hasattr(stat, "UF_IMMUTABLE")),
                                reason="BSD/macOS file flags (chflags uchg) needed")


def _spec(tmp_path):
    return write_spec(tmp_path / "spec.yaml",
                      [{"op": "set_text", "slide": 1, "shape": "title", "text": "Changed"}])


@needs_unix_perms
def test_H8_apply_into_read_only_dir(cli, tmp_path):
    """H8: apply -o into a read-only dir -> exit 1, nothing written there."""
    src = build_basic_deck(tmp_path / "in.pptx", n=2)
    ro = tmp_path / "ro"
    ro.mkdir()
    ro.chmod(0o555)
    try:
        r = cli("apply", src, _spec(tmp_path), "-o", ro / "out.pptx")
        listing = list(ro.iterdir())
    finally:
        ro.chmod(0o755)
    assert_clean_exit(r, allowed=(1,))
    assert listing == []


@needs_uchg
@needs_unix_perms
def test_H8_apply_onto_locked_file(cli, tmp_path):
    """H8: apply -o onto a locked (uchg) file whose write fails -> exit 1, file intact, no temp left."""
    src = build_basic_deck(tmp_path / "in.pptx", n=2)
    outdir = tmp_path / "share"
    outdir.mkdir()
    locked = build_basic_deck(outdir / "TEST_MOCK_locked.pptx", n=1)
    before = md5_file(locked)
    os.chflags(locked, stat.UF_IMMUTABLE)
    try:
        r = cli("apply", src, _spec(tmp_path), "-o", locked)
        listing = sorted(p.name for p in outdir.iterdir())
        after = md5_file(locked)
    finally:
        os.chflags(locked, 0)
    assert_clean_exit(r, allowed=(1,))
    assert after == before
    assert listing == ["TEST_MOCK_locked.pptx"], f"temp/partial files left: {listing}"


@needs_unix_perms
def test_H8_apply_onto_read_only_file_in_read_only_dir(cli, tmp_path):
    """H8: apply -o onto an existing read-only file in a read-only dir -> exit 1, file intact."""
    src = build_basic_deck(tmp_path / "in.pptx", n=2)
    outdir = tmp_path / "share"
    outdir.mkdir()
    target = build_basic_deck(outdir / "TEST_MOCK_ro.pptx", n=1)
    before = md5_file(target)
    target.chmod(0o444)
    outdir.chmod(0o555)
    try:
        r = cli("apply", src, _spec(tmp_path), "-o", target)
        listing = sorted(p.name for p in outdir.iterdir())
    finally:
        outdir.chmod(0o755)
        target.chmod(0o644)
    assert_clean_exit(r, allowed=(1,))
    assert md5_file(target) == before
    assert listing == ["TEST_MOCK_ro.pptx"]


def _push_setup(tmp_path):
    work_dir, share, bk = tmp_path / "work", tmp_path / "share", tmp_path / "bk"
    for d in (work_dir, share, bk):
        d.mkdir()
    work = build_basic_deck(work_dir / "work.pptx", n=3)
    target = build_basic_deck(share / "target.pptx", n=2)
    (bk / "backups").mkdir()
    (bk / "backups" / "TEST_MOCK earlier backup.pptx").write_bytes(b"old backup")
    return work, target, bk


@needs_unix_perms
def test_H8_push_into_read_only_target(cli, tmp_path):
    """H8: push onto a read-only target in a read-only dir -> exit 1, target and backups untouched."""
    work, target, bk = _push_setup(tmp_path)
    before_t, before_bk = md5_file(target), snapshot(bk)
    expect = md5_file(target)
    target.chmod(0o444)
    target.parent.chmod(0o555)
    try:
        r = cli("push", work, target, "--expect-md5", expect, "--backup-dir", bk, "--settle", "0")
        listing = sorted(p.name for p in target.parent.iterdir())
    finally:
        target.parent.chmod(0o755)
        target.chmod(0o644)
    assert_clean_exit(r, allowed=(1,))
    assert md5_file(target) == before_t
    assert listing == ["target.pptx"]
    assert snapshot(bk) == before_bk, "backup dir changed although the push failed"


@needs_uchg
@needs_unix_perms
def test_H8_push_onto_locked_target(cli, tmp_path):
    """H8: push onto a locked (uchg) target -> exit 1, target and backups untouched."""
    work, target, bk = _push_setup(tmp_path)
    before_t, before_bk = md5_file(target), snapshot(bk)
    os.chflags(target, stat.UF_IMMUTABLE)
    try:
        r = cli("push", work, target, "--expect-md5", before_t, "--backup-dir", bk,
                "--settle", "0")
        after = md5_file(target)
    finally:
        os.chflags(target, 0)
    assert_clean_exit(r, allowed=(1,))
    assert after == before_t
    assert snapshot(bk) == before_bk, "backup dir changed although the push failed"
