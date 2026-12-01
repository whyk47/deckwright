"""
build.py - outline + template -> deck. The shell every component draws into.

For each slide in the outline:
  1. pick the layout: the section's position in the tracker family (renamed to the
     outline's sections; a position with no layout gets a duplicated one, with the
     highlight moved), the appendix / divider layout, or `template_layout:` by name;
  2. fill the title placeholder with the topic sentence, the sources placeholder
     with "Source: ...", and add the page number the layout defines;
  3. drop every other empty placeholder;
  4. split the content box into the layout's regions and hand each one to its
     component's render(ctx, box, inputs); a component not yet built draws a
     labelled frame so the geometry can still be inspected.

With the generated frame (the default) the deck's master and layouts are generated
(master.py): nothing of the template's masters, layouts or slides is carried over; it
gives values only (size, theme colours and fonts, title style, guides, palette, logo
image). With `furniture: template` its slides are removed and its masters, layouts,
guides and palette are kept. Nothing is drawn outside the content box the contract reports.
"""

import json
import re
from copy import deepcopy
from dataclasses import dataclass, field
from pathlib import Path

from lxml import etree
from pptx import Presentation
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.opc.package import Part
from pptx.opc.packuri import PackURI
from pptx.oxml.ns import qn
from pptx.parts.slide import SlideLayoutPart
from pptx.util import Pt

from deckwright import components                # noqa: E402
from deckwright import contract as contract_mod  # noqa: E402
from deckwright import furniture                 # noqa: E402
from deckwright import icons as icons_mod         # noqa: E402
from deckwright import master as master_mod       # noqa: E402
from deckwright import prims                    # noqa: E402
from deckwright import regions                   # noqa: E402
from deckwright import spec                      # noqa: E402
from deckwright import style                     # noqa: E402
from deckwright import textfit                   # noqa: E402
from deckwright.schema import has_number, validate     # noqa: E402

R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


@dataclass
class SlideReport:
    id: str
    layout: str
    section: str
    issues: list = field(default_factory=list)
    title: str = ""
    sources: list = field(default_factory=list)
    needs_source: bool = False       # a component's figures are facts that need citing
    stage: str = None                # the tracker stage the slide lights (generated frame)
    content: list = None             # [l, t, r, b] EMU the components drew inside
    component: str = None


@dataclass
class BuildReport:
    output: str
    template: str
    tracker: list = field(default_factory=list)
    layout_notes: list = field(default_factory=list)
    slides: list = field(default_factory=list)
    roles: dict = field(default_factory=dict)   # the colours components drew with
    furniture: str = "template"                 # generated | template
    frame: dict = field(default_factory=dict)   # generated frame: guides, rows (EMU)

    @property
    def issue_count(self):
        return sum(len(s.issues) for s in self.slides)

    def to_json(self):
        return json.dumps({"output": self.output, "template": self.template, "tracker": self.tracker,
                           "layout_notes": self.layout_notes, "roles": self.roles,
                           "furniture": self.furniture, "frame": self.frame,
                           "slides": [vars(s) for s in self.slides]}, indent=2)


# ------------------------------------------------------------ template surgery
FILL_SLACK = int(0.5 * 914400)    # a region may leave at most this much of its box empty


def unfilled(box, shapes, slide_w):
    """No large whitespace: the drawn shapes' extent against the region's box ->
    an issue naming the empty band, or None. Off-slide shapes (the palette) don't count."""
    xs = [s for s in shapes if s.width and s.height and s.left < slide_w]
    if not xs:
        return None
    top = min(s.top for s in xs)
    bottom = max(s.top + s.height for s in xs)
    left = min(s.left for s in xs)
    right = max(s.left + s.width for s in xs)
    v = box.height - (min(bottom, box.bottom) - max(top, box.top))
    h = box.width - (min(right, box.right) - max(left, box.left))
    out = []
    if v > FILL_SLACK:
        out.append("%.2fin of its %.2fin height" % (v / 914400.0, box.height / 914400.0))
    if h > FILL_SLACK:
        out.append("%.2fin of its %.2fin width" % (h / 914400.0, box.width / 914400.0))
    return ("leaves %s empty (fill the region)" % " and ".join(out)) if out else None


def drop_all_slides(prs):
    """Remove the template's slides, and everything that points at them: PowerPoint
    sections (p14:sectionLst) and custom shows. A dangling section entry makes
    PowerPoint reject the file as corrupt."""
    lst = prs.slides._sldIdLst
    for sld in list(lst):
        prs.part.drop_rel(sld.rId)
        lst.remove(sld)
    root = prs.part._element
    for ext in root.iter(qn("p:ext")):
        if ext.find("{http://schemas.microsoft.com/office/powerpoint/2010/main}sectionLst") is not None:
            ext.getparent().remove(ext)
            break
    shows = root.find(qn("p:custShowLst"))
    if shows is not None:
        root.remove(shows)


def _layout_obj(prs, li):
    return prs.slide_masters[li.master].slide_layouts[li.index]


def _tracker_cells(layout, tracker):
    """The table cells behind tracker.cells, in the same (row-major, non-empty) order."""
    shp = next((s for s in layout.shapes if s.has_table and s.name == tracker.shape), None)
    if shp is None:
        return None, []
    cells = [c for row in shp.table.rows for c in row.cells if c.text.strip()]
    return shp, cells


def _set_cell_text(cell, text):
    """Replace a cell's text, keeping the first run's formatting."""
    tf = cell.text_frame
    p0 = tf.paragraphs[0]
    for p in tf.paragraphs[1:]:
        p._p.getparent().remove(p._p)
    runs = p0.runs
    if runs:
        runs[0].text = text
        for r in runs[1:]:
            r._r.getparent().remove(r._r)
    else:
        p0.add_run().text = text


TRACKER_MIN_PT = 9      # furniture, not body text: the template's own trackers run 10-14pt


def _fit_tracker(shapes_cells, names, fonts):
    """Fit the renamed sections on one line each (measured bold: the highlight is bold).
    Columns are first resized to their names within the table's width ("Executive
    Summary" takes more than "Impact"); only if that is not enough does the text shrink,
    uniformly across the family. -> (old_pt, new_pt, fits)."""
    shp, cells = shapes_cells[0]
    total = sum(c.width for c in shp.table.columns)
    tc = cells[0]._tc
    pr = tc.find(qn("a:tcPr"))
    margins = sum(int(pr.get(k, 91440)) if pr is not None else 91440 for k in ("marL", "marR"))
    xml = tc.xml
    m = re.search(r'<a:rPr[^>]*\bsz="(\d+)"', xml)
    old = int(m.group(1)) / 100.0 if m else 18.0
    face = re.search(r'<a:latin typeface="([^"]+)"', xml)
    family = face.group(1) if face else "+mn-lt"
    if family.startswith("+mj"):
        family = fonts.get("major") or "Arial"
    elif family.startswith("+"):
        family = fonts.get("minor") or "Arial"
    needs = lambda sz: [int(textfit.width_pt(n, family, sz, True) * textfit.EMU_PER_PT
                            / textfit.WIDTH_SAFETY) + margins for n in names]
    size = old
    while sum(needs(size)) > total and size - 1 >= TRACKER_MIN_PT:
        size -= 1
    need = needs(size)
    fits = sum(need) <= total
    if max(need) > total // len(names):
        # uneven names: each column gets its need plus an equal share of the slack
        slack = max(0, total - sum(need)) // len(names)
        widths = [n + slack for n in need] if fits else [total // len(names)] * len(names)
        widths[-1] = total - sum(widths[:-1])
        for s, _ in shapes_cells:
            grid = s._element.graphic.graphicData.tbl.tblGrid
            for col, w in zip(grid.findall(qn("a:gridCol")), widths):
                col.set("w", str(w))
    if size != old:
        for _, cs in shapes_cells:
            for c in cs:
                for el in c._tc.iter(qn("a:rPr"), qn("a:endParaRPr")):
                    el.set("sz", str(int(size * 100)))
    return old, size, fits


def _swap_format(ca, cb):
    """Swap two cells' fills, borders and run formatting, leaving their text in place."""
    ta, tb = ca._tc, cb._tc
    pa, pb = ta.find(qn("a:tcPr")), tb.find(qn("a:tcPr"))
    if pa is not None and pb is not None:
        ia, ib = ta.index(pa), tb.index(pb)
        na, nb = deepcopy(pb), deepcopy(pa)
        ta.remove(pa)
        tb.remove(pb)
        ta.insert(ia, na)
        tb.insert(ib, nb)

    def first_rpr(tc):
        r = tc.find(".//" + qn("a:rPr"))
        return deepcopy(r) if r is not None else None

    ra, rb = first_rpr(ta), first_rpr(tb)
    for tc, new in ((ta, rb), (tb, ra)):
        if new is None:
            continue
        for old in tc.findall(".//" + qn("a:rPr")):
            old.getparent().replace(old, deepcopy(new))


def _resize_tracker(shp, n):
    """Make a one-row tracker table exactly n columns wide, keeping its total width."""
    tbl = shp.table
    if len(tbl.rows) != 1 or len(tbl.columns) == n:
        return
    grid = shp._element.graphic.graphicData.tbl.tblGrid
    tr = tbl.rows[0]._tr
    cols, tcs = grid.findall(qn("a:gridCol")), tr.findall(qn("a:tc"))
    while len(cols) > n:
        grid.remove(cols.pop())
        tr.remove(tcs.pop())
    while len(cols) < n:
        new_col, new_tc = deepcopy(cols[-1]), deepcopy(tcs[-1])
        cols[-1].addnext(new_col)
        tcs[-1].addnext(new_tc)
        cols.append(new_col)
        tcs.append(new_tc)
    each = shp.width // n
    for c in cols:
        c.set("w", str(each))
    cols[-1].set("w", str(shp.width - each * (n - 1)))


OWNED_RELS = (RT.TAGS, RT.OLE_OBJECT, RT.PACKAGE)


def _clone_part(part):
    """A byte-for-byte copy of a leaf part (tags XML, OLE blob) under a fresh name."""
    base = re.sub(r"\d*(\.\w+)$", r"%d\1", str(part.partname))
    return Part(PackURI(part.package.next_partname(base)), part.content_type, part.package, part.blob)


def duplicate_layout(prs, layout, name):
    """Copy a slide layout part (XML + relationships) and register it on its master."""
    src = layout.part
    pkg = src.package
    el = deepcopy(src._element)
    new = SlideLayoutPart(pkg.next_partname("/ppt/slideLayouts/slideLayout%d.xml"),
                          src.content_type, pkg, el)
    idmap = {}
    for rid, rel in src.rels.items():
        if rel.is_external:
            idmap[rid] = new.rels.get_or_add_ext_rel(rel.reltype, rel.target_ref)
        elif rel.reltype in OWNED_RELS:
            # tags and embedded objects belong to one part; sharing them corrupts the file
            idmap[rid] = new.relate_to(_clone_part(rel.target_part), rel.reltype)
        else:
            idmap[rid] = new.rels.get_or_add(rel.reltype, rel.target_part)
    for e in el.iter():
        for k, v in list(e.attrib.items()):
            if k.startswith("{%s}" % R_NS) and v in idmap:
                e.set(k, idmap[v])
    el.cSld.set("name", name)
    master_part = layout.slide_master.part
    rid = master_part.relate_to(new, RT.SLIDE_LAYOUT)
    used = [int(x.get("id")) for m in prs.slide_masters
            for x in m.part._element.iter(qn("p:sldLayoutId"))]
    used += [int(x.get("id")) for x in prs.part._element.iter(qn("p:sldMasterId"))]
    lst = master_part._element.find(qn("p:sldLayoutIdLst"))
    entry = etree.SubElement(lst, qn("p:sldLayoutId"))
    entry.set("id", str(max(used) + 1))
    entry.set(qn("r:id"), rid)
    return next(l for l in layout.slide_master.slide_layouts if l.part is new)


def prepare_sections(prs, contract, sections, report):
    """-> {section name: (SlideLayout, LayoutInfo)} after renaming and duplicating."""
    fam = contract.section_layouts(n=len(sections))
    out = {}
    if not fam or not sections:
        return out
    cells_before = fam[0].tracker.cells
    renamed = []
    for li in fam:
        layout = _layout_obj(prs, li)
        shp, cells = _tracker_cells(layout, li.tracker)
        if shp is None:
            continue
        _resize_tracker(shp, len(sections))
        shp, cells = _tracker_cells(layout, li.tracker)
        for c, name in zip(cells, sections):
            _set_cell_text(c, name)
        renamed.append((shp, cells))
    if renamed:
        old, size, fits = _fit_tracker(renamed, sections, contract.master.fonts)
        if size != old:
            report.layout_notes.append("tracker text %gpt -> %gpt to fit the section names" % (old, size))
        if not fits:
            report.layout_notes.append("tracker: a section name wraps even at %gpt; shorten it"
                                       % TRACKER_MIN_PT)
        if li.tracker.highlight >= len(sections):
            report.layout_notes.append("%s highlights position %d, beyond the %d sections"
                                       % (li.name, li.tracker.highlight + 1, len(sections)))
    by_pos = {li.tracker.highlight: li for li in fam if li.tracker.highlight < len(sections)}
    report.tracker = list(sections)
    if len(sections) != len(cells_before):
        report.layout_notes.append("tracker resized from %d to %d cells" % (len(cells_before), len(sections)))
    for i, name in enumerate(sections):
        if i in by_pos:
            li = by_pos[i]
            out[name] = (_layout_obj(prs, li), li)
            continue
        # no layout highlights this position: duplicate the nearest one and move the highlight
        src_pos = min(by_pos, key=lambda p: (abs(p - i), p))
        src_li = by_pos[src_pos]
        new_layout = duplicate_layout(prs, _layout_obj(prs, src_li), "%s (%s)" % (src_li.name, name))
        shp, cells = _tracker_cells(new_layout, src_li.tracker)
        if shp is not None and src_pos < len(cells) and i < len(cells):
            _swap_format(cells[src_pos], cells[i])
        report.layout_notes.append("duplicated layout '%s' for section '%s'" % (src_li.name, name))
        out[name] = (new_layout, src_li)
    return out


def choose_layout(prs, contract, slide, sections_map):
    """-> (SlideLayout, LayoutInfo) for one slide."""
    if slide.template_layout:
        li = contract.layout(slide.template_layout)
        return _layout_obj(prs, li), li
    sec = slide.section
    if sec in sections_map:
        return sections_map[sec]
    role = {"appendix": "appendix", "none": "divider"}.get(sec.lower())
    for r in ([role] if role else []) + [contract_mod.role_of(sec, None)]:
        found = contract.by_role(r)
        if found:
            return _layout_obj(prs, found[0]), found[0]
    if sections_map:
        return next(iter(sections_map.values()))
    li = next(li for li in contract.master.layouts if li.title_idx is not None)
    return _layout_obj(prs, li), li


# ------------------------------------------------------------ slide furniture
def _sources_fallback(sl, layout, li, sources):
    """A layout without a sources slot (appendix layouts often lack one) gets a text box
    at the height and size the master's other layouts use, aligned to this layout's
    content box (an appendix bar can occupy the usual left edge). A master with no
    sources slot anywhere gets a 10pt line in the content box's last 0.3in."""
    H = sl.part.package.presentation_part.presentation.slide_height
    spot = None
    for other in layout.slide_master.slide_layouts:
        for ph in other.placeholders:
            if ph.placeholder_format.type != PP_PLACEHOLDER.BODY or ph.top is None:
                continue
            if ph.top + ph.height / 2 > H * 0.85 and ph.width > 2 * 914400:
                m = re.search(r'\bsz="(\d+)"', ph._element.xml)
                left = max(ph.left, li.content.left)
                spot = (left, ph.top, ph.width - (left - ph.left), ph.height,
                        int(m.group(1)) / 100.0 if m else 8,
                        (ph.text_frame.margin_left, ph.text_frame.margin_right))
                break
        if spot:
            break
    if spot is None:
        c, h = li.content, int(0.3 * 914400)
        spot = (c.left, c.bottom - h, c.width, h, 10, (0, 0))
    left, top, width, height, size, margins = spot
    box = sl.shapes.add_textbox(left, top, width, height)
    tf = box.text_frame
    tf.word_wrap = True
    tf.margin_left, tf.margin_right = margins
    tf.vertical_anchor = prims.ANCHOR["m"]
    r = tf.paragraphs[0].add_run()
    r.text = "Source: " + "; ".join(sources)
    r.font.size = Pt(size)
    box.name = "Sources (fallback)"
    return top


def _fill_furniture(sl, layout, li, s, rep):
    """Title, sources, page number. Returns the content box, shortened if a fallback
    sources line had to be placed inside it."""
    keep = set()
    content = li.content
    if li.title_idx is not None:
        try:
            ph = sl.placeholders[li.title_idx]
            ph.text_frame.text = s.title
            keep.add(li.title_idx)
        except KeyError:
            rep.issues.append("title placeholder idx %d missing on slide" % li.title_idx)
    if s.sources:
        if li.sources_idx is not None:
            try:
                sl.placeholders[li.sources_idx].text_frame.text = "Source: " + "; ".join(s.sources)
                keep.add(li.sources_idx)
            except KeyError:
                rep.issues.append("sources placeholder missing; sources not placed")
        else:
            top = _sources_fallback(sl, layout, li, s.sources)
            if top is None:
                rep.issues.append("no sources placeholder on this master; sources not placed")
            elif top - contract_mod.HALF_GRID < content.bottom:
                content = contract_mod.Box(content.left, content.top, content.right,
                                           top - contract_mod.HALF_GRID)
    for ph in list(sl.placeholders):
        if ph.placeholder_format.idx not in keep:
            ph._element.getparent().remove(ph._element)
    if li.number == "placeholder":
        for lph in layout.placeholders:
            if lph.placeholder_format.type == PP_PLACEHOLDER.SLIDE_NUMBER:
                sl.shapes._spTree.append(deepcopy(lph._element))
                break
    return content


def _generated_frame(prs, tprs, c, deck, theme, base, assets, sections, report, base_lay):
    """Plan the code-drawn frame and build one layout per tracker state on the generated
    master. The template (`tprs`) is read for geometry and the logo image only.
    -> (Frame, {state: layout}, {section: stage index}, labels)."""
    settings = deck.settings
    labels, stage_of = furniture.stages(sections, settings.get("tracker"))
    logo, logo_size, note = furniture.logo_source(tprs, c, settings, base, assets)
    if note:
        report.layout_notes.append(note)
    frame = furniture.plan(tprs, c, settings, logo_size)
    opts = frame.opts = furniture.frame_opts(settings)
    size, cells = furniture.place_tracker(frame, labels, opts["tracker_font"] or theme.font_body, extra=["Appendix"],
                                          pt=opts["tracker_pt"], current_pt=opts["tracker_current_pt"])
    used = {stage_of.get(s.section) for s in deck.slides if s.section.lower() not in ("appendix", "none")
            and not any(r.component == "cover" for r in s.regions)}
    states = sorted(v for v in used if v is not None) + ([None] if None in used else [])
    if any(s.section.lower() == "appendix" for s in deck.slides):
        states.append(furniture.APPENDIX)
    title_idx = next(iter(base_lay.placeholders)).placeholder_format.idx
    furniture.add_sources_placeholder(base_lay, frame, theme, opts)
    layouts = furniture.make_layouts(prs, base_lay, title_idx, frame, theme, labels, logo, states,
                                     duplicate_layout, size, cells, furniture.tracker_style(settings), opts)
    report.tracker = list(labels)
    report.layout_notes += frame.notes
    report.frame = {"left": frame.left, "right": frame.right,
                    "title": [frame.title.left, frame.title.top, frame.title.right, frame.title.bottom],
                    "row": [frame.row.left, frame.row.top, frame.row.right, frame.row.bottom],
                    "stage_of": {k: (labels[v] if v is not None else None) for k, v in stage_of.items()},
                    "sources_pt": opts["sources_pt"], "sources_above": frame.sources_above is not None,
                    "title_bar": bool(settings.get("title_bar")),
                    "band": frame.band.right if frame.band is not None else None}
    return frame, layouts, stage_of, labels


def _with_defaults(deck, region, rep):
    """`component_defaults: {exec_summary: {...}}` in `deck:` (or the project profile) gives a
    component's options unless the slide sets them; the merged inputs are checked again."""
    d = (deck.settings.get("component_defaults") or {}).get(region.component)
    if not d:
        return region.inputs
    inputs = dict(d, **region.inputs)
    mod = components.get(region.component)
    for e in validate(inputs, mod.SCHEMA, region.name) if hasattr(mod, "SCHEMA") else []:
        rep.issues.append("component_defaults.%s: %s" % (region.component, e))
    return inputs


def _fill_frame(sl, frame, s, theme, rep):
    """Title and sources on a generated-frame slide. -> the content box."""
    # the frame layout keeps two placeholders: the topic sentence and the sources line
    title = next((p for p in sl.placeholders if p.placeholder_format.idx != furniture.SOURCES_IDX), None)
    if title is None:
        rep.issues.append("frame layout lost its title placeholder")
    else:
        title.text_frame.text = s.title
        _fit_title(title, frame, s.title, theme, rep)
    keep = {furniture.SOURCES_IDX} | ({title.placeholder_format.idx} if title is not None else set())
    for ph in list(sl.placeholders):
        if ph.placeholder_format.idx not in keep:
            ph._element.getparent().remove(ph._element)
    opts = getattr(frame, "opts", None)
    shape, ok = furniture.sources(sl, frame, s.sources, theme, opts)
    if shape is None:
        rep.issues.append("frame layout lost its sources placeholder")
    elif not ok:
        rep.issues.append("sources line does not fit two lines at %gpt; shorten it"
                          % (opts["sources_pt"] if opts else furniture.SOURCE_PT))
    return frame.content


TITLE_MIN_PT = 18          # a topic sentence shrinks to fit its box, never below this


def _fit_title(ph, frame, text, theme, rep):
    """Shrink the topic sentence when the deck font is wider than the template's (a
    font in a box sized for another): the template's size if it fits, else the largest
    that does, down to TITLE_MIN_PT."""
    if getattr(frame, "title_pt", None):         # section label: small caps line
        from pptx.dml.color import RGBColor
        from pptx.enum.text import MSO_ANCHOR
        ph.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        for p in ph.text_frame.paragraphs:
            for r in p.runs:
                r.text = r.text.upper()
                r.font.size = Pt(frame.title_pt)
                r.font.bold = True
                r.font.color.rgb = RGBColor.from_string(theme.primary)
        return
    st = getattr(frame, "title_style", None)
    if not st:
        return
    box = ph if ph.height else frame.title
    h = int((box.height or frame.title.height) * 0.95)          # a little slack for PowerPoint's line box
    fit = textfit.fit(text, box.width or frame.title.width, h, theme.font_head, st["size"],
                      min(st["size"], TITLE_MIN_PT), bold=st["bold"], step=0.5)
    if fit.size < st["size"]:
        for p in ph.text_frame.paragraphs:
            for r in p.runs:
                r.font.size = Pt(fit.size)
    if not fit.ok:
        rep.issues.append("topic sentence does not fit at %gpt; cut about %d words" % (fit.size, fit.words_over))


def _pending(ctx, box, region):
    s = prims.rect(ctx, box, fill=style.tint(ctx.theme.light, 0.3), line=ctx.theme.muted, lw=0.75)
    s.line.dash_style = prims.MSO_LINE_DASH_STYLE.DASH
    keys = ", ".join(k for k in region.inputs if k != "source")
    prims.label(ctx, s, "%s\n(render pending: %s)" % (region.component, keys), textfit.MIN_PT,
                ctx.theme.text)


def _apply_settings(deck, c):
    """`font:` sets the deck font (`font: false` keeps the template's); `palette_extra:` adds
    named status colours (e.g. red, amber, green) to the palette, so verify accepts them."""
    st = deck.settings
    if st.get("font"):
        c.master.fonts = {"major": st["font"], "minor": st["font"]}
    for hexc in st.get("palette_extra") or []:
        hexc = str(hexc).lstrip("#").upper()
        if hexc not in c.master.palette:
            c.master.palette.append(hexc)


def resolve_links(links, slide_of):
    """Turn each requested jump into a PowerPoint slide hyperlink; a target id that is not a slide is an issue."""
    for slide, run, target, where in links:
        dest = slide_of.get(target)
        if dest is None:
            rep = next((r for sl, r in slide_of.values() if sl is slide), None)
            if rep is not None:
                rep.issues.append("%s: link to '%s', but no slide has that id (%s)"
                                  % (where, target, ", ".join(slide_of)))
            continue
        rid = slide.part.relate_to(dest[0].part, RT.SLIDE)
        rPr = run._r.get_or_add_rPr()
        for old in rPr.findall(qn("a:hlinkClick")):
            rPr.remove(old)
        rPr.add_hlinkClick(rid).set("action", "ppaction://hlinksldjump")


def build(outline, out, template=None, master=None):
    """Build the deck. Returns (BuildReport, DeckSpec). Raises ValueError on outline errors."""
    deck = spec.parse(outline)
    tpath = Path(template or deck.settings.get("template") or "")
    if not tpath.is_absolute() and not tpath.exists():
        tpath = Path(outline).parent / tpath
    if not tpath.exists():
        raise FileNotFoundError("template not found: %s" % tpath)
    c = contract_mod.read_contract(tpath, master if master is not None else deck.settings.get("master"))
    spec.check(deck, c)
    if deck.errors:
        raise ValueError("outline has %d errors; run `deckwright check` first:\n%s"
                         % (len(deck.errors), "\n".join(str(e) for e in deck.errors)))
    report = BuildReport(str(out), str(tpath))
    sections = deck.sections()
    _apply_settings(deck, c)
    theme = style.from_master(c.master, deck.settings.get("roles"))
    textfit.BIG_PT = deck.settings.get("big_pt")
    report.roles = {k: getattr(theme, k) for k in
                    ("primary", "secondary", "accent", "light", "text", "muted", "line")}
    base = Path(outline).resolve().parent
    assets = Path(out).resolve().parent / (Path(out).stem + "_assets")
    icons = deck.settings.get("icons") or []
    icon_dirs = [d if Path(d).is_absolute() else base / d
                 for d in ([icons] if isinstance(icons, str) else icons)]
    tprs = Presentation(str(tpath))
    generated = deck.settings.get("furniture", "generated") == "generated"
    if generated:
        # the deck's master and layouts are generated; the template gives values only
        report.furniture = "generated"
        prs, base_lay, title_st = master_mod.generate(tprs, c, theme, furniture.base_layout(c),
                                                      deck.settings.get("title_size"))
        frame, frame_layouts, stage_of, labels = _generated_frame(prs, tprs, c, deck, theme, base, assets,
                                                                  sections, report, base_lay)
        frame.title_style = title_st
        if deck.settings.get("content_to_frame"):
            master_mod.set_bottom_guide(prs, frame.content.bottom)
        divider = None
        if any(s.section.lower() == "none" for s in deck.slides):
            divider = master_mod.divider_layout(prs, base_lay, duplicate_layout, theme, frame,
                                                prs.slide_height, title_st["size"])
        cover_lay = None
        if any(any(r.component == "cover" for r in s.regions) for s in deck.slides):
            cover_lay = duplicate_layout(prs, base_lay, "Deck - cover")
            title_idx = next(iter(base_lay.placeholders)).placeholder_format.idx
            furniture._strip(cover_lay, title_idx)
            for el in list(cover_lay.shapes._spTree):
                ph_el = el.find(".//" + qn("p:ph"))
                if ph_el is not None and int(ph_el.get("idx", "0")) == furniture.SOURCES_IDX:
                    cover_lay.shapes._spTree.remove(el)
            ph = furniture._title_ph(cover_lay, title_idx)
            ph.left = prs.slide_width + int(0.2 * 914400)
            ph.top = 0
            ph.width = int(20.0 * 914400)
            ph.height = int(10.0 * 914400)
        sections_map = {}
    else:
        prs = tprs
        drop_all_slides(prs)
        sections_map = prepare_sections(prs, c, sections, report)

    links, slide_of = [], {}             # (slide, run, target id, where); slide id -> (slide, report)
    for s in deck.slides:
        is_cover = any(r.component == "cover" for r in s.regions)
        framed = generated and s.section.lower() != "none" and not is_cover
        if is_cover:
            layout, li = (cover_lay, None) if generated else choose_layout(prs, c, s, sections_map)
        elif framed:
            sec = s.section.lower()
            st = furniture.APPENDIX if sec == "appendix" else stage_of.get(s.section)
            layout, li = frame_layouts[st], None
        elif generated:
            layout, li = divider, None
        else:
            layout, li = choose_layout(prs, c, s, sections_map)
        if any(getattr(components.get(r.component), "NO_SOURCES", False) for r in s.regions):
            s.sources = []                     # e.g. the executive summary: no sources line
        rep = SlideReport(s.id, layout.name, s.section, title=s.title, sources=list(s.sources))
        if is_cover:
            rep.component = "cover"
        rep.needs_source = any(getattr(components.get(r.component), "NEEDS_SOURCE", False)
                               and has_number(r.inputs) for r in s.regions)
        sl = prs.slides.add_slide(layout)
        if generated and s.template_layout:
            rep.issues.append("template_layout '%s' ignored: the deck's layouts are generated"
                              % s.template_layout)
        if is_cover:
            if generated:
                try:
                    title_idx = next(iter(base_lay.placeholders)).placeholder_format.idx
                    ph = next((p for p in sl.placeholders if p.placeholder_format.idx == title_idx), None)
                    if ph is not None:
                        ph.text_frame.text = s.title
                except Exception:
                    pass
            content = contract_mod.Box(0, 0, prs.slide_width, prs.slide_height)
        elif framed:
            rep.stage = "Appendix" if st == furniture.APPENDIX else (labels[st] if st is not None else None)
            content = _fill_frame(sl, frame, s, theme, rep)
            if st == furniture.APPENDIX and frame.band is not None:
                content = frame.band_content
        elif generated:
            _fill_frame(sl, frame, s, theme, rep)
            content = frame.content
        else:
            content = _fill_furniture(sl, layout, li, s, rep)
        if s.section.lower() == "none" and any(getattr(components.get(r.component), "FULL_BLEED", False)
                                               for r in s.regions):
            content = contract_mod.Box(0, 0, prs.slide_width, prs.slide_height)   # e.g. divider
        if generated:
            furniture.palette_boxes(sl, c.master.palette, prs.slide_width)
        rep.content = [content.left, content.top, content.right, content.bottom]
        ctx = prims.Ctx(sl, theme, base=base, icon_dirs=icon_dirs, icon_cache=icons_mod.CACHE)
        ctx.links = links
        slide_of[s.id] = (sl, rep)
        boxes = regions.split(content, s.layout)
        for region in s.regions:
            ctx.where = "%s %s (%s)" % (s.id, region.name, region.component)
            box = boxes[region.name]
            ctx.icon_unique = True
            mod = components.get(region.component)
            if components.drawable(region.component):
                n0 = len(sl.shapes)
                extra = mod.render(ctx, box, _with_defaults(deck, region, rep)) or []
                ctx.issues.extend("%s: %s" % (ctx.where, e) for e in extra)
                if not getattr(mod, "FILLS_ITSELF", False):
                    empty = unfilled(box, list(sl.shapes)[n0:], prs.slide_width)
                    if empty:
                        ctx.issue(empty)
            else:
                _pending(ctx, box, region)
        rep.issues.extend(ctx.issues)
        if s.notes:
            sl.notes_slide.notes_text_frame.text = s.notes
        report.slides.append(rep)

    resolve_links(links, slide_of)
    if generated:
        master_mod.drop_unused_layouts(prs)
    Path(out).parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out))
    Path(str(out) + ".build.json").write_text(report.to_json(), encoding="utf-8")
    return report, deck
