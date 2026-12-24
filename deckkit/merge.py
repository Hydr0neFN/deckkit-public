"""Copy slides as part graphs (DESIGN.md "Revision 2"): duplicate inside a deck, import from another.

One recursive clone handles every object type (pictures, charts + embedded workbooks, SmartArt,
video/audio, OLE, notes): the new part gets the source blob and the SAME rIds, so every r:id /
r:embed / r:link inside the copied XML stays valid without rewriting it.
"""
import hashlib
import posixpath
import random
import re
import sys

from lxml import etree
from pptx import Presentation
from pptx.presentation import Presentation as PresentationType
from pptx.opc.constants import RELATIONSHIP_TARGET_MODE as RTM
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.opc.package import PartFactory, XmlPart, _Relationship

from deckkit.util import NS

# Binary payloads: shared inside one package, copied once (sha1-deduplicated) into another.
MEDIA_RTS = {RT.IMAGE, RT.MEDIA, RT.VIDEO, RT.AUDIO,
             "http://schemas.microsoft.com/office/2007/relationships/hdphoto"}
P14 = "{http://schemas.microsoft.com/office/powerpoint/2010/main}"
P14_CREATION_ID = P14 + "creationId"
R_NS = "{%s}" % NS["r"]
P = "{%s}" % NS["p"]
SHAPE_TAGS = {P + t for t in ("sp", "pic", "graphicFrame", "grpSp", "cxnSp")}


def _log(msg):
    print(f"merge: {msg}", file=sys.stderr)


class _Cloner:
    """State of one duplicate/import operation (memo: shared targets are cloned once)."""

    def __init__(self, src_pkg, dst_prs):
        self.dst_prs = dst_prs
        self.dst_pkg = dst_prs.part.package
        self.same = src_pkg is self.dst_pkg
        self.memo = {}        # source partname -> new part
        self.layouts = {}     # source layout partname -> destination layout part
        self._by_sha1 = None  # (sha1, content type) -> destination binary part

    # -- slide entry point -------------------------------------------------------------------

    def slide(self, src_part, position):
        """Clone src_part and register it in sldIdLst as slide `position` (1-based)."""
        pres_part = self.dst_prs.part

        def attach(new):  # relate first, so next_partname sees the new part while recursing
            sld_ids = pres_part._element.get_or_add_sldIdLst()
            sld_id = sld_ids.add_sldId(pres_part.relate_to(new, RT.SLIDE))
            sld_ids.remove(sld_id)
            sld_ids.insert(position - 1, sld_id)

        new = self._clone(src_part, attach)
        # PowerPoint keys slides by p14:creationId; two slides sharing one confuse merge/compare.
        for el in new._element.iter(P14_CREATION_ID):
            el.set("val", str(random.randint(1, 2**32 - 1)))
        return new

    # -- generic part-graph clone -------------------------------------------------------------

    def _clone(self, src, attach):
        new = PartFactory(self._next_partname(src.partname), src.content_type, self.dst_pkg,
                          src.blob)
        self.memo[src.partname] = new
        attach(new)
        dropped = []
        for rel in list(src.rels.values()):
            def add(target, rel=rel):
                mode = RTM.EXTERNAL if rel.is_external else RTM.INTERNAL
                new.rels._rels[rel.rId] = _Relationship(new.rels._base_uri, rel.rId,
                                                         rel.reltype, mode, target)
            if rel.is_external:
                add(rel.target_ref)
                continue
            target, rt = rel.target_part, rel.reltype
            if target.partname in self.memo:
                add(self.memo[target.partname])
            elif rt == RT.SLIDE_LAYOUT:
                add(self._layout(target))
            elif rt == RT.NOTES_MASTER:
                add(target if self.same else self.dst_prs.part.notes_master_part)
            elif rt == RT.SLIDE:
                if self.same:
                    add(target)
                else:
                    dropped.append(rel.rId)
            elif rt in MEDIA_RTS:
                self._media(target, add)
            else:
                self._clone(target, add)
        if dropped:
            self._drop_slide_links(new, dropped)
        return new

    def _next_partname(self, partname):
        """Same directory, next free index of the same stem: chart1.xml -> chartN.xml."""
        d, base = posixpath.split(str(partname))
        stem, ext = posixpath.splitext(base)
        stem = re.sub(r"\d+$", "", stem).replace("%", "%%")
        return self.dst_pkg.next_partname(posixpath.join(d, stem + "%d" + ext))

    def _media(self, src, attach):
        if self.same:
            return attach(src)
        if self._by_sha1 is None:
            self._by_sha1 = {(hashlib.sha1(p.blob).hexdigest(), p.content_type): p
                             for p in self.dst_pkg.iter_parts() if not isinstance(p, XmlPart)}
        key = (hashlib.sha1(src.blob).hexdigest(), src.content_type)
        if key in self._by_sha1:
            self.memo[src.partname] = self._by_sha1[key]
            return attach(self._by_sha1[key])
        self._by_sha1[key] = self._clone(src, attach)

    def _layout(self, src_layout):
        if self.same:
            return src_layout
        if src_layout.partname not in self.layouts:
            want = src_layout.slide_layout
            layouts = [lo for m in self.dst_prs.slide_masters for lo in m.slide_layouts]
            typ = want._element.get("type")
            hit, how = next(((lo, "same name") for lo in layouts if lo.name == want.name),
                            (None, None))
            if hit is None and typ:
                hit, how = next(((lo, "same type") for lo in layouts
                                 if lo._element.get("type") == typ), (None, None))
            if hit is None:
                hit, how = layouts[0], "first layout"
            _log(f"layout {want.name!r} -> {hit.name!r} ({how})")
            self.layouts[src_layout.partname] = hit.part
        return self.layouts[src_layout.partname]

    @staticmethod
    def _drop_slide_links(part, rids):
        """Links to slides of another deck cannot be carried over: remove the action."""
        _strip_rid_elements(part, rids)
        _log(f"{part.partname}: dropped {len(rids)} link(s) to slides of the source deck")


# -- sections and slide removal (H2, H4) -----------------------------------------------------------

def sync_sections(prs):
    """Keep p14:sectionLst consistent with sldIdLst: drop ids that no longer exist (or are listed
    twice), list every unlisted slide in the section of the slide before it (the first slide: in
    the first section), and order each section's ids like the slides. No sectionLst: no-op."""
    root = prs.part._element
    sections = [sec for sec in root.iter(P14 + "section")]
    if not sections or root.find(P + "sldIdLst") is None:
        return
    lists = []
    for sec in sections:
        lst = sec.find(P14 + "sldIdLst")
        lists.append(lst if lst is not None else etree.SubElement(sec, P14 + "sldIdLst"))
    order = [e.get("id") for e in root.find(P + "sldIdLst")]
    pos, owner = {sid: k for k, sid in enumerate(order)}, {}
    for lst in lists:
        for e in list(lst):
            if e.get("id") in pos and e.get("id") not in owner:
                owner[e.get("id")] = (lst, e)
            else:
                lst.remove(e)
    prev = None
    for sid in order:
        if sid not in owner:
            new = etree.Element(P14 + "sldId", id=sid)
            if prev is None:
                lists[0].insert(0, new)
                owner[sid] = (lists[0], new)
            else:
                lst, before = owner[prev]
                before.addnext(new)
                owner[sid] = (lst, new)
        prev = sid
    for lst in lists:
        lst[:] = sorted(lst, key=lambda e: pos[e.get("id")])


def _strip_rid_elements(part, rids, on_remove=None):
    """Remove every element of the part's XML that carries an r:* attribute naming one of rids."""
    for el in list(part._element.iter()):
        if isinstance(el.tag, str) and el.getparent() is not None \
                and any(k.startswith(R_NS) and v in rids for k, v in el.attrib.items()):
            if on_remove:
                on_remove(el)
            el.getparent().remove(el)


def _owner_id(el):
    """id of the shape a link element hangs on (the enclosing shape's cNvPr)."""
    for anc in el.iterancestors():
        if anc.tag in SHAPE_TAGS:
            c = anc.find(".//" + P + "cNvPr")
            return None if c is None else c.get("id")
    return None


def _link_sources(prs, doomed):
    """[(label, part)] of every part that can hold a link to a slide: all parts reachable from the
    presentation part, not going through a doomed slide (its notes page is dropped with it); the
    presentation part itself is excluded (remove_slides handles slide list, shows, sections)."""
    labels = {}
    for k, s in enumerate(prs.slides, 1):
        labels[s.part] = f"S{k}"
        for rel in s.part.rels.values():  # s.notes_slide would create a missing notes page
            if rel.reltype == RT.NOTES_SLIDE and not rel.is_external:
                labels[rel.target_part] = f"S{k} notes"
    seen, todo, out = {prs.part} | set(doomed), [prs.part], []
    while todo:
        part = todo.pop()
        for rel in part.rels.values():
            tgt = None if rel.is_external else rel.target_part
            if tgt is not None and tgt not in seen:
                seen.add(tgt)
                todo.append(tgt)
                out.append((labels.get(tgt, str(tgt.partname)), tgt))
    return out


def _strip_blob_links(part, rids, on_remove):
    """Same as _strip_rid_elements for a part python-pptx holds as bytes (SmartArt data, ...)."""
    try:
        root = etree.fromstring(part.blob, etree.XMLParser(resolve_entities=False, no_network=True))
    except etree.XMLSyntaxError:
        return
    n = 0
    for el in list(root.iter()):
        if isinstance(el.tag, str) and el.getparent() is not None \
                and any(k.startswith(R_NS) and v in rids for k, v in el.attrib.items()):
            on_remove(el)
            el.getparent().remove(el)
            n += 1
    if n:
        part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def drop_slide_links(prs, doomed):
    """Remove hyperlink/action links (hlinkClick, hlinkHover, ...) that point at the slide parts in
    `doomed` from every other part of the package (slides, layouts, masters, notes, charts,
    SmartArt data, ...): the element goes, the shape stays, the rel goes. Warns on stderr
    `S<n> #<shape id>` per link (n: slide number before the removal; `S<n> notes #<id>` for a notes
    page, other parts by part name)."""
    for where, part in _link_sources(prs, doomed):
        rids = {rid for rid, rel in part.rels.items()
                if rel.reltype == RT.SLIDE and not rel.is_external and rel.target_part in doomed}
        if not rids:
            continue

        def warn(el, where=where):
            print(f"warning: {where} #{_owner_id(el)}: link to a removed slide dropped "
                  f"(shape kept)", file=sys.stderr)

        if hasattr(part, "_element"):
            _strip_rid_elements(part, rids, warn)
        else:
            _strip_blob_links(part, rids, warn)
        for rid in rids:
            part.rels.pop(rid)


def remove_slides(prs, sld_ids):
    """Remove the slides behind these p:sldId elements and every reference to them: links from
    other slides (see drop_slide_links), custom-show entries (a show left empty goes, with its
    showPr reference), presentation rels, section entries. Without this a removed slide that is
    still linked stays reachable and its part name collides with the renumbered ones."""
    pres = prs.part
    doomed = {pres.related_part(s.rId) for s in sld_ids}
    drop_slide_links(prs, doomed)
    root = pres._element
    for show in list(root.iter(P + "custShow")):
        if show.getparent().tag != P + "custShowLst":
            continue  # p:showPr/p:custShow is a reference by id, handled below
        for sld in list(show.iter(P + "sld")):
            rid = sld.get(R_NS + "id")
            if rid in pres.rels and not pres.rels[rid].is_external \
                    and pres.rels[rid].target_part in doomed:
                sld.getparent().remove(sld)
        if show.find(".//" + P + "sld") is None:
            show_id = show.get("id")
            lst = show.getparent()
            lst.remove(show)
            if len(lst) == 0:
                lst.getparent().remove(lst)
            for ref in list(root.iter(P + "custShow")):
                if ref.getparent().tag == P + "showPr" and ref.get("id") == show_id:
                    ref.getparent().remove(ref)
    for sld_id in sld_ids:
        sld_id.getparent().remove(sld_id)
    for rid, rel in list(pres.rels.items()):
        if not rel.is_external and rel.reltype == RT.SLIDE and rel.target_part in doomed:
            pres.rels.pop(rid)
    sync_sections(prs)


# -- public API ----------------------------------------------------------------------------------

def duplicate(prs, n, after=None):
    """Copy slide n (1-based) to position after+1 (default: right after n). Returns position."""
    count = len(prs.slides)
    after = n if after is None else after
    if not 1 <= n <= count or not 0 <= after <= count:
        raise ValueError(f"duplicate: slide {n} / after {after} out of range (deck has {count})")
    _Cloner(prs.part.package, prs).slide(prs.slides[n - 1].part, after + 1)
    sync_sections(prs)
    return after + 1


def import_slides(prs, src, nums, at=None, name=None):
    """Copy slides `nums` of `src` (Presentation or path) into prs, the first one becoming
    slide `at` (default: appended). Refuses a slide size differing by more than 0.1%. Returns the new positions."""
    if not isinstance(src, PresentationType):
        name, src = name or str(src), Presentation(str(src))
    # 0.1% tolerance: decks re-saved by other tools drift by a few hundred EMU (12191695 vs 12192000)
    if any(abs(a - b) > b // 1000 for a, b in ((src.slide_width, prs.slide_width),
                                                (src.slide_height, prs.slide_height))):
        raise ValueError(f"import: slide size of {name} ({src.slide_width}x{src.slide_height}"
                         f" EMU) differs from the deck ({prs.slide_width}x{prs.slide_height})")
    count = len(prs.slides)
    at = count + 1 if at is None else at
    if not 1 <= at <= count + 1:
        raise ValueError(f"import: at {at} out of range 1..{count + 1}")
    bad = [k for k in nums if not 1 <= k <= len(src.slides)]
    if bad:
        raise ValueError(f"import: slides {bad} not in {name} (1..{len(src.slides)})")
    cloner = _Cloner(src.part.package, prs)
    for i, k in enumerate(nums):
        cloner.slide(src.slides[k - 1].part, at + i)
    sync_sections(prs)
    return list(range(at, at + len(nums)))
