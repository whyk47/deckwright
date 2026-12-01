"""
master.py - the deck's slide master and layouts, generated from code.

A built deck never carries the template's master, layouts or slides. The deck starts from python-pptx's blank package; from the template it
reads values only, and writes them onto a master of its own:

    slide size            the template's
    theme                 the template's colour slots and fonts, renamed "Deck"
    title style           size, weight, colour, alignment and anchor of the template's
                          topic sentence (a colour off the palette falls back to theme.text)
    palette               off-screen squares right of the slide, in contract order
    guides                p15 guides at the template's content box
    layouts               "Deck - base" (the topic sentence, nothing else) and
                          "Deck - divider" (a section divider: the title mid-slide by a bar)

The palette squares and guides mean contract.read_contract() reads a built deck the way
it read the template, so verify's checks hold. The logo is the template's image, written
to a file and placed by furniture.py; no shape is copied from the template.
"""


from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, PP_PLACEHOLDER
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn


EMU_IN = 914400
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
P15_NS = "http://schemas.microsoft.com/office/powerpoint/2012/main"
GUIDE_EXT = "{27BBF7A9-308A-43DC-89C8-2F10F3537804}"
GUIDE_UNIT = 1587.5                     # p15:guide pos is in 1/8 pt
SCHEME = {"tx1": "dk1", "bg1": "lt1", "tx2": "dk2", "bg2": "lt2"}
SWATCH = int(0.3 * EMU_IN)
SWATCH_STEP = int(0.4 * EMU_IN)
BASE, DIVIDER = "Deck - base", "Deck - divider"
TITLE_TYPES = (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE)


# ------------------------------------------------------------------ read the template
def _ph_match(master, ph):
    """The master placeholder a layout placeholder inherits from."""
    kind = ph.placeholder_format.type
    want = TITLE_TYPES if kind in TITLE_TYPES else (kind,)
    for m in master.placeholders:
        if m.placeholder_format.type in want:
            return m
    return None


def _lvl1(el):
    """a:lvl1pPr of a placeholder's lstStyle (or a txStyles entry), else None."""
    if el is None:
        return None
    return el.find(".//" + qn("a:lvl1pPr"))


def title_style(tprs, contract, layout_idx, title_idx, palette_ok):
    """The template's topic-sentence style as values:
    {size, bold, color, align, anchor, autofit}. `palette_ok(hex)` says whether a colour is
    allowed for text; one that is not is left out (the theme's text colour is used)."""
    tm = tprs.slide_masters[contract.default_master]
    layout = tm.slide_layouts[layout_idx]
    ph = next(p for p in layout.placeholders if p.placeholder_format.idx == title_idx)
    mph = _ph_match(tm, ph)
    styles = tm._element.find(qn("p:txStyles"))
    kind = "p:titleStyle" if ph.placeholder_format.type in TITLE_TYPES else "p:bodyStyle"
    master_style = styles.find(qn(kind)) if styles is not None else None

    rprs = [r for r in ph._element.iter(qn("a:rPr"))][:1]
    chain = rprs + [x.find(qn("a:defRPr")) for x in
                    (_lvl1(ph._element.find(".//" + qn("a:lstStyle"))),
                     _lvl1(mph._element.find(".//" + qn("a:lstStyle")) if mph is not None else None),
                     _lvl1(master_style)) if x is not None]
    chain = [c for c in chain if c is not None]
    ppr = [x for x in (_lvl1(ph._element.find(".//" + qn("a:lstStyle"))),
                       _lvl1(mph._element.find(".//" + qn("a:lstStyle")) if mph is not None else None),
                       _lvl1(master_style)) if x is not None]
    out = {"size": 24, "bold": False, "color": None, "align": "l", "anchor": "ctr", "autofit": None}
    for c in chain:
        if c.get("sz"):
            out["size"] = int(c.get("sz")) / 100.0
            break
    for c in chain:
        if c.get("b") is not None:
            out["bold"] = c.get("b") in ("1", "true")
            break
    theme = contract.master.theme
    for c in chain:
        fill = c.find(qn("a:solidFill"))
        if fill is None:
            continue
        srgb, sch = fill.find(qn("a:srgbClr")), fill.find(qn("a:schemeClr"))
        if srgb is not None:
            hexc = srgb.get("val").upper()
        elif sch is not None:
            hexc = theme.get(SCHEME.get(sch.get("val"), sch.get("val")))
        else:
            hexc = None
        if hexc and palette_ok(hexc):
            out["color"] = hexc
        break
    for p in ppr:
        if p.get("algn"):
            out["align"] = p.get("algn")
            break
    bodies = [o._element.find(".//" + qn("a:bodyPr")) for o in (ph, mph) if o is not None]
    bodies = [b for b in bodies if b is not None]
    out["anchor"] = next((b.get("anchor") for b in bodies if b.get("anchor")), "ctr")
    out["autofit"] = next((k for b in bodies for k in ("a:normAutofit", "a:spAutoFit", "a:noAutofit")
                           if b.find(qn(k)) is not None), None)
    return out


# ------------------------------------------------------------------ write the master
def _set_theme(master, contract):
    part = master.part.part_related_by(RT.THEME)
    root = etree.fromstring(part.blob)
    root.set("name", "Deck")
    clr = root.find(".//" + qn("a:clrScheme"))
    clr.set("name", "Deck")
    for slot, hexc in contract.master.theme.items():
        el = clr.find(qn("a:" + slot))
        if el is None:
            continue
        for kid in list(el):
            el.remove(kid)
        etree.SubElement(el, qn("a:srgbClr")).set("val", hexc)
    fs = root.find(".//" + qn("a:fontScheme"))
    fs.set("name", "Deck")
    fonts = contract.master.fonts or {}
    for tag, key in (("a:majorFont", "major"), ("a:minorFont", "minor")):
        latin = fs.find(qn(tag)).find(qn("a:latin"))
        if fonts.get(key):
            latin.set("typeface", fonts[key])
    # the palette as the theme's custom colours: PowerPoint's colour picker offers them on
    # every slide, under "Custom Colors"
    old = root.find(qn("a:custClrLst"))
    if old is not None:
        root.remove(old)
    cust = etree.Element(qn("a:custClrLst"))
    for i, hexc in enumerate(contract.master.palette, 1):
        cc = etree.SubElement(cust, qn("a:custClr"))
        cc.set("name", "Deck %d %s" % (i, hexc))
        etree.SubElement(cc, qn("a:srgbClr")).set("val", hexc)
    after = [root.find(qn(t)) for t in ("a:extraClrSchemeLst", "a:objectDefaults", "a:themeElements")]
    anchor = next(a for a in after if a is not None)
    anchor.addnext(cust)
    part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _strip_to_title(owner):
    """Remove every shape but the title placeholder."""
    tree = owner.shapes._spTree
    keep = None
    for sh in list(owner.shapes):
        if sh.is_placeholder and sh.placeholder_format.type in TITLE_TYPES and keep is None:
            keep = sh
            continue
        tree.remove(sh._element)
    return keep


def _title_style_xml(master, st, theme):
    """The master's title style: the template's values, our XML."""
    ts = master._element.find(qn("p:txStyles")).find(qn("p:titleStyle"))
    lvl = ts.find(qn("a:lvl1pPr"))
    lvl.set("algn", st["align"])
    d = lvl.find(qn("a:defRPr"))
    d.set("sz", str(int(round(st["size"] * 100))))
    d.set("b", "1" if st["bold"] else "0")
    for kid in list(d):
        if kid.tag == qn("a:solidFill"):
            d.remove(kid)
    fill = etree.Element(qn("a:solidFill"))
    etree.SubElement(fill, qn("a:srgbClr")).set("val", st["color"] or theme.text)
    d.insert(0, fill)


def _title_body(ph, st):
    bp = ph._element.txBody.find(qn("a:bodyPr"))
    for k in list(bp):
        bp.remove(k)
    bp.set("anchor", st["anchor"])
    bp.set("wrap", "square")
    for k in ("lIns", "rIns", "tIns", "bIns"):      # the text, not the box, sits on the guides
        bp.set(k, "0")
    if st["autofit"]:
        etree.SubElement(bp, qn(st["autofit"]))


def _adopt_onto(owner, scratch):
    """Move a scratch slide's drawn shapes onto a master or layout."""
    tree = owner.shapes._spTree
    nid = max([int(c.get("id")) for c in tree.iter(qn("p:cNvPr"))] + [1])
    for sh in list(scratch.shapes):
        el = sh._element
        for c in el.iter(qn("p:cNvPr")):
            nid += 1
            c.set("id", str(nid))
        tree.append(el)


def _palette_and_guides(prs, master, contract, box):
    """Palette squares off-screen right of the slide (one column, then the next), and the
    content box as p15 guides, so read_contract() finds both on the built deck."""
    W, H = prs.slide_width, prs.slide_height
    scratch = prs.slides.add_slide(master.slide_layouts[0])
    for ph in list(scratch.placeholders):
        ph._element.getparent().remove(ph._element)
    per_col = max(1, (H - SWATCH) // SWATCH_STEP)
    for i, hexc in enumerate(contract.master.palette):
        col, row = divmod(i, per_col)
        s = scratch.shapes.add_shape(MSO_SHAPE.RECTANGLE, W + int(0.2 * EMU_IN) + col * SWATCH_STEP,
                                     int(0.2 * EMU_IN) + row * SWATCH_STEP, SWATCH, SWATCH)
        s.fill.solid()
        s.fill.fore_color.rgb = RGBColor.from_string(hexc)
        s.line.fill.background()
        s.name = "Palette %d" % (i + 1)
    _adopt_onto(master, scratch)
    lst = prs.slides._sldIdLst
    for sld in list(lst):
        prs.part.drop_rel(sld.rId)
        lst.remove(sld)

    root = master._element
    ext_lst = root.find(qn("p:extLst"))
    if ext_lst is None:
        ext_lst = etree.SubElement(root, qn("p:extLst"))
    ext = etree.SubElement(ext_lst, qn("p:ext"))
    ext.set("uri", GUIDE_EXT)
    gl = etree.SubElement(ext, "{%s}sldGuideLst" % P15_NS, nsmap={"p15": P15_NS})
    for n, (orient, emu) in enumerate((("vert", box.left), ("vert", box.right),
                                       ("horz", box.top), ("horz", box.bottom)), 1):
        g = etree.SubElement(gl, "{%s}guide" % P15_NS)
        g.set("id", str(n))
        if orient == "horz":
            g.set("orient", "horz")
        g.set("pos", str(int(round(emu / GUIDE_UNIT))))
        g.set("userDrawn", "1")
        clr = etree.SubElement(g, "{%s}clr" % P15_NS)          # PowerPoint requires it
        etree.SubElement(clr, qn("a:srgbClr")).set("val", "F26B43")


def generate(tprs, contract, theme, base_li, title_size=None):
    """-> (prs, {"base": layout, "divider": layout}, title style) for a fresh deck.
    `title_size` (deck: title_size) replaces the template's topic-sentence size, for templates
    whose layouts leave it to a master default the slides then override."""
    prs = Presentation()
    prs.slide_width, prs.slide_height = tprs.slide_width, tprs.slide_height
    master = prs.slide_master
    _set_theme(master, contract)
    keep = next(l for l in master.slide_layouts if l.name == "Title Only")
    for lay in list(master.slide_layouts):
        if lay is not keep:
            master.slide_layouts.remove(lay)
    master._element.find(qn("p:cSld")).set("name", "Deck")

    allowed = set(contract.master.palette) | set(contract.master.theme.values()) | {"000000", "FFFFFF"}
    st = title_style(tprs, contract, base_li.index, base_li.title_idx, lambda h: h in allowed)
    if title_size:
        st["size"] = float(title_size)
    mtitle = _strip_to_title(master)
    _title_style_xml(master, st, theme)
    _title_body(mtitle, st)

    keep.name = BASE
    ltitle = _strip_to_title(keep)
    _title_body(ltitle, st)
    _palette_and_guides(prs, master, contract, base_li.content)
    return prs, keep, st


def set_bottom_guide(prs, emu):
    """Move the generated master's bottom guide (`content_to_frame`), so verify reads the
    content box the frame gives."""
    for g in prs.slide_master._element.iter("{%s}guide" % P15_NS):
        if g.get("id") == "4":
            g.set("pos", str(int(round(emu / GUIDE_UNIT))))


def divider_layout(prs, base, duplicate_layout, theme, frame, H, title_pt):
    """A section divider: the title mid-slide on the guides, a brand bar to its left."""
    lay = duplicate_layout(prs, base, DIVIDER)
    ph = next(p for p in lay.placeholders)
    h = int(1.2 * EMU_IN)
    bar_w = int(0.12 * EMU_IN)
    top = (H - h) // 2
    ph.left, ph.top, ph.width, ph.height = frame.left + bar_w + int(0.2 * EMU_IN), top, \
        frame.right - frame.left - bar_w - int(0.2 * EMU_IN), h
    scratch = prs.slides.add_slide(lay)
    for p in list(scratch.placeholders):
        p._element.getparent().remove(p._element)
    s = scratch.shapes.add_shape(MSO_SHAPE.RECTANGLE, frame.left, top, bar_w, h)
    s.fill.solid()
    s.fill.fore_color.rgb = RGBColor.from_string(theme.primary)
    s.line.fill.background()
    s.name = "Furniture: Divider bar"
    _adopt_onto(lay, scratch)
    lst = prs.slides._sldIdLst
    for sld in list(lst):
        if prs.part.related_part(sld.rId) is scratch.part:
            prs.part.drop_rel(sld.rId)
            lst.remove(sld)
    lst_style = ph._element.txBody.find(qn("a:lstStyle"))
    lvl = etree.SubElement(lst_style, qn("a:lvl1pPr"))
    etree.SubElement(lvl, qn("a:defRPr")).set("sz", str(int(round(max(28, 1.5 * title_pt)) * 100)))
    return lay


def drop_unused_layouts(prs):
    used = {sl.slide_layout.part for sl in prs.slides}
    for m in prs.slide_masters:
        for lay in list(m.slide_layouts):
            if lay.part not in used:
                m.slide_layouts.remove(lay)
