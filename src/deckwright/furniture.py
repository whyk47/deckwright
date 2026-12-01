"""
furniture.py - the frame every content slide carries, drawn from code.

    top     the topic sentence (the template's title placeholder, moved to the guides),
            the company logo at the right guide, centred on the title row, and a divider
            under the row. `top_divider: false` swaps the divider for an accent bar left
            of the topic sentence.
    bottom  a divider (`bottom_divider: false` drops it) over one row: the sources at the
            left guide, the section tracker, the page number at the right guide.

The frame is built once per tracker state as a slide layout ("Deck - <stage>"), so the
tracker, logo and dividers sit on the layout like a hand-made template and cannot be
nudged on a slide; only the sources line is drawn per slide. Master shapes are hidden on
these layouts (their palette squares sit off-screen and are still read by the contract).

Tracker stages (`deck: tracker:`):

    (absent) | auto | 4   one stage per outline section, the executive summary left out:
                          Insights, <Rec 1>, <Rec 2>, Impact
    3                     Insights, Recommendation, Impact; every recommendation section
                          lights the middle stage
    [a, b, c, ...]        these labels: a section lights the label it equals, else by role
                          (insight -> first, impact -> last, recommendations in between)
    false                 no tracker

Executive summary slides carry no tracker; appendix slides carry one "Appendix" stage in
its place. The tracker's cells are equal width (the longest name sets it) and it is
centred on the slide's centre line; it is drawn in one of two styles
(`tracker_style:`, see tracker_style()). Frame text is black, white or a palette colour,
12pt, except the sources line at 10pt. `logo: path` replaces the template's logo (`logo: false`
drops it); the template's logo is its image, never its shape. The layouts are copies of
the generated base layout (master.py). Shapes are named "Furniture: ..." so verify can
tell frame from content.
"""

import re
from copy import deepcopy
from dataclasses import dataclass, field
from pathlib import Path

from pptx.oxml.ns import qn
from pptx.enum.shapes import MSO_SHAPE_TYPE

from deckwright import contract as contract_mod   # noqa: E402
from deckwright import prims                      # noqa: E402
from deckwright import textfit                    # noqa: E402
from deckwright.contract import Box          # noqa: E402
from deckwright.style import on              # noqa: E402

EMU_IN = 914400
PREFIX = "Furniture: "
ROW_H = int(0.40 * EMU_IN)           # the bottom row: sources | tracker | page number
ROW_MARGIN = int(0.03 * EMU_IN)      # row bottom to slide edge: the row sits on the bottom edge
RULE_GAP = int(0.05 * EMU_IN)        # divider to the row (or title) it separates
GAP = int(0.12 * EMU_IN)             # between neighbours in a row
BAR_W = int(0.07 * EMU_IN)           # the accent bar beside the title (no top divider)
TITLE_MARGIN = int(0.15 * EMU_IN)    # the title row starts at least this far below the top edge
LOGO_MAX_W = int(2.0 * EMU_IN)
NUMBER_W = int(0.45 * EMU_IN)
SOURCES_WANT = int(2.6 * EMU_IN)     # below this the tracker moves off centre to make room
SOURCES_MIN = int(1.6 * EMU_IN)      # the sources line keeps at least this much of the row
FURNITURE_PT = 12                    # page number: the 12pt floor holds for the frame too
TRACKER_PT = 16                      # the tracker's stage names
SOURCES_IDX = 13                     # the sources placeholder on every frame layout
SWATCH = int(0.45 * EMU_IN)          # palette boxes parked right of every slide
SWATCH_GAP = int(0.08 * EMU_IN)
SOURCE_PT = 10                       # the sources line may be smaller than the page number
BAND_W = int(0.27 * EMU_IN)          # `appendix_band`: the full-height strip down the left edge
BAND_GAP = int(0.18 * EMU_IN)        # band -> appendix title and content
SOURCES_ABOVE_H = int(0.28 * EMU_IN)  # `sources_above`: two small lines
TRACKER_PAD = int(0.14 * EMU_IN)     # each side of a stage name
CUE_H = int(0.05 * EMU_IN)           # the bar on top of the lit stage (bar style)
DEFAULT_THREE = ["Insights", "Recommendation", "Impact"]
APPENDIX = "appendix"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
SHAPE_TAGS = {qn(t) for t in ("p:sp", "p:pic", "p:cxnSp", "p:graphicFrame", "p:grpSp")}


# ------------------------------------------------------------------ stages
def _role(section):
    return contract_mod.role_of(section, None)


def stages(sections, cfg=None):
    """-> (labels, {section: stage index or None}). See the module docstring."""
    body = [s for s in sections if _role(s) != "exec_summary"]
    if cfg is False or (isinstance(cfg, str) and cfg.lower() in ("false", "none", "off")):
        return [], {s: None for s in sections}
    if cfg in (None, "auto", 4, "4"):
        return list(body), {s: (body.index(s) if s in body else None) for s in sections}
    labels = DEFAULT_THREE if cfg in (3, "3") else [str(x) for x in cfg]
    out, recs = {}, [s for s in body if _role(s) not in ("insight", "impact")
                     and s.lower() not in [l.lower() for l in labels]]
    middle = list(range(1, len(labels) - 1)) or [0]
    for s in sections:
        low = [l.lower() for l in labels]
        if s.lower() in low:
            out[s] = low.index(s.lower())
        elif _role(s) == "exec_summary":
            out[s] = None
        elif _role(s) == "insight":
            out[s] = 0
        elif _role(s) == "impact":
            out[s] = len(labels) - 1
        else:
            k = recs.index(s) if s in recs else 0
            out[s] = middle[min(k, len(middle) - 1)] if len(middle) > 1 else middle[0]
    return labels, out


def check_config(settings):
    """Errors in the furniture settings, as strings."""
    errs = []
    t = settings.get("tracker")
    if t is not None and t is not False and t not in (3, 4, "3", "4", "auto") and not (
            isinstance(t, list) and t and all(isinstance(x, (str, int, float)) for x in t)):
        errs.append("tracker: use auto, 3, 4, false, or a list of stage labels")
    if isinstance(t, list) and len(t) < 2:
        errs.append("tracker: a list needs at least two stages")
    for k in ("top_divider", "bottom_divider", "content_to_frame", "sources_above", "appendix_band"):
        if k in settings and not isinstance(settings[k], bool):
            errs.append("%s: true or false" % k)
    tp = settings.get("title_pt")
    if tp is not None and (isinstance(tp, bool) or not isinstance(tp, (int, float)) or not 10 <= tp <= 40):
        errs.append("title_pt: a size from 10 to 40")
    tm = settings.get("title_margin")
    if tm is not None and (isinstance(tm, bool) or not isinstance(tm, (int, float)) or not 0 <= tm <= 1):
        errs.append("title_margin: inches from 0 to 1")
    tb = settings.get("title_bar")
    if tb is not None and not (isinstance(tb, list) and len(tb) == 4 and all(
            isinstance(v, (int, float)) and not isinstance(v, bool) and 0 <= v <= 14 for v in tb)):
        errs.append("title_bar: [x, y, w, h] in inches")
    lg = settings.get("logo")
    if lg is not None and lg is not False and not isinstance(lg, str):
        errs.append("logo: a file path, or false")
    if settings.get("tracker_style") not in (None, "bar", "text"):
        errs.append("tracker_style: bar or text")
    font = settings.get("font")
    if font is not None and font is not False:
        if not isinstance(font, str) or not textfit.font_ok(font):
            errs.append("font: %r is not a font PowerPoint can load here (false keeps the template's)" % (font,))
    f = settings.get("furniture")
    if f is not None and f not in ("generated", "template"):
        errs.append("furniture: generated (default) or template")
    for k, lo, hi in (("title_size", 10, 40), ("tracker_pt", 8, 24), ("tracker_current_pt", 8, 24),
                      ("sources_pt", 6, 14)):
        v = settings.get(k)
        if v is not None and (isinstance(v, bool) or not isinstance(v, (int, float)) or not lo <= v <= hi):
            errs.append("%s: a size from %d to %d" % (k, lo, hi))
    for k in ("frame_colour", "sources_colour"):
        v = settings.get(k)
        if v is not None and v not in ROLES and not re.fullmatch(r"#?[0-9A-Fa-f]{6}", str(v)):
            errs.append("%s: a palette role (%s) or a hex colour" % (k, ", ".join(ROLES)))
    tf = settings.get("tracker_font")
    if tf is not None:
        if not isinstance(tf, str) or not textfit.font_ok(tf):
            errs.append("tracker_font: %r is not a font PowerPoint can load here" % (tf,))
    if settings.get("sources_label") is not None and not isinstance(settings.get("sources_label"), str):
        errs.append("sources_label: text such as 'Source(s): '")
    return errs


ROLES = ("primary", "deep", "secondary", "accent", "text")   # palette roles a frame colour may name


def colour_of(v, theme, default="primary"):
    """A frame colour: a palette role resolved against this deck's theme (template), else a fixed hex. Unset means `default`, so the frame follows the palette."""
    return getattr(theme, v or default) if (v or default) in ROLES else v


def frame_opts(settings):
    """The frame's type settings from `deck:` (or the project profile), with the defaults
    the frame had before profiles: tracker 16pt throughout in the deck font, sources
    "Source: " at 10pt, the frame drawn in the primary colour."""
    hexc = lambda v: v if v in ROLES else str(v).lstrip("#").upper() if v else None
    pt = settings.get("tracker_pt", TRACKER_PT)
    return {"tracker_pt": pt, "tracker_current_pt": settings.get("tracker_current_pt", pt),
            "tracker_font": settings.get("tracker_font"),
            "frame_colour": hexc(settings.get("frame_colour")),
            "sources_pt": settings.get("sources_pt", SOURCE_PT),
            "sources_label": settings.get("sources_label", "Source: "),
            "sources_label_bold": "sources_label" in settings,
            "sources_colour": hexc(settings.get("sources_colour"))}


# ------------------------------------------------------------------ geometry
@dataclass
class Frame:
    left: int                       # the guides the frame is drawn to
    right: int
    title: Box
    logo: Box = None
    bar: Box = None                 # accent bar beside the title (no top divider)
    top_rule: int = None            # y of the top divider
    bottom_rule: int = None
    row: Box = None
    number: Box = None
    tracker: Box = None
    sources: Box = None
    content: Box = None
    notes: list = field(default_factory=list)
    title_pt: float = None          # `title_pt:` short section label instead of a topic sentence
    mid: int = None                 # the slide's vertical centre line; the tracker is centred on it
    sources_above: Box = None       # `sources_above: true`: the sources line's own full-width row
    band: Box = None                # `appendix_band: true`: appendix slides trade bar and tracker for it
    band_title: Box = None          # the appendix title, clear of the band
    band_content: Box = None        # the appendix content box, clear of the band


def _template_logo(prs, contract, base_li):
    """(picture element, owning part) of the template's logo: a picture in the top band at
    the right, on the section layout first, then the master."""
    m = prs.slide_masters[contract.default_master]
    W = prs.slide_width
    layout = m.slide_layouts[base_li.index]
    for owner in (layout, m):
        for sh in owner.shapes:
            if sh.shape_type != MSO_SHAPE_TYPE.PICTURE or sh.top is None:
                continue
            if 0 <= sh.top < EMU_IN and sh.left > W / 2 and sh.height < 1.2 * EMU_IN and sh.left < W:
                return sh, owner.part
    return None, None


def base_layout(contract):
    fam = contract.section_layouts()
    if fam:
        return fam[0]
    for li in contract.master.layouts:
        if li.title_idx is not None and li.role not in ("divider", "appendix"):
            return li
    return next(li for li in contract.master.layouts if li.title_idx is not None)


def plan(prs, contract, settings, logo_size=None):
    """The frame's geometry for this template. `logo_size` is the (w, h) of the logo image
    in EMU at its template size, or None for no logo."""
    W, H = prs.slide_width, prs.slide_height
    li = base_layout(contract)
    layout = prs.slide_masters[contract.default_master].slide_layouts[li.index]
    L, R = li.content.left, li.content.right
    ph = next(p for p in layout.placeholders if p.placeholder_format.idx == li.title_idx)
    th = ph.height
    margin = int(settings["title_margin"] * EMU_IN) if "title_margin" in settings else TITLE_MARGIN
    t_top = max(ph.top, margin)                # a title flush with the slide edge (Pitch Deck: 0in)
    t_bot = t_top + th
    f = Frame(L, R, Box(L, t_top, R, t_bot), mid=W // 2)
    title_left, title_right = L, R
    if logo_size:
        w, h = logo_size
        scale = min(1.0, th * 0.85 / float(h), LOGO_MAX_W / float(w))
        w, h = int(w * scale), int(h * scale)
        cy = t_top + th // 2
        f.logo = Box(R - w, cy - h // 2, R, cy - h // 2 + h)
        title_right = f.logo.left - GAP
    top_rule = settings.get("top_divider", True)
    if top_rule:
        f.top_rule = max(t_bot, f.logo.bottom if f.logo else 0) + RULE_GAP
    else:
        if settings.get("title_bar"):          # a block pinned to the slide corner
            x, y, w, h = (int(v * EMU_IN) for v in settings["title_bar"])
            f.bar = Box(x, y, x + w, y + h)
            title_left = x + w + int(0.14 * EMU_IN)   # text 0.14in clear of the bar
        else:
            inset = th // 6
            f.bar = Box(L, t_top + inset, L + BAR_W, t_bot - inset)
            title_left = L + BAR_W + GAP
    f.title = Box(title_left, t_top, title_right, t_bot)
    f.title_pt = settings.get("title_pt")

    row_bottom = H - ROW_MARGIN
    f.row = Box(L, row_bottom - ROW_H, R, row_bottom)
    if settings.get("bottom_divider", True):
        f.bottom_rule = f.row.top - RULE_GAP
    f.number = Box(R - NUMBER_W, f.row.top, R, f.row.bottom)
    if settings.get("sources_above"):       # the sources line spans the slide above the tracker row
        f.sources_above = Box(L, f.row.top - SOURCES_ABOVE_H, R, f.row.top)
    floor = (f.bottom_rule if f.bottom_rule is not None else
             f.sources_above.top if f.sources_above is not None else f.row.top) - contract_mod.HALF_GRID
    ceil = (f.top_rule if f.top_rule is not None else t_bot) + contract_mod.HALF_GRID
    bottom = floor if settings.get("content_to_frame") else min(li.content.bottom, floor)   # down to the rule
    f.content = Box(L, max(li.content.top, ceil), R, bottom)
    if f.content.top != li.content.top or f.content.bottom != li.content.bottom:
        f.notes.append("content box %s (guides %s) to clear the frame"
                       % (f.content.inches(), li.content.inches()))
    if settings.get("appendix_band"):
        f.band = Box(0, 0, BAND_W, H)
        inner = max(L, BAND_W + BAND_GAP)
        f.band_title = Box(inner, f.title.top, f.title.right, f.title.bottom)
        f.band_content = Box(inner, f.content.top, f.content.right, f.content.bottom)
    return f


def tracker_style(settings):
    """`tracker_style:` bar | text. Default follows the top divider. bar: plain stage
    names, the lit one bold on a light tint under a theme-colour bar. text: every stage name
    in the theme colour, the lit one bold, no fills."""
    st = settings.get("tracker_style")
    if st in ("bar", "text"):
        return st
    return "bar" if settings.get("top_divider", True) else "text"


def _name_w(name, font, size):
    return int(textfit.width_pt(name, font, size, True) * textfit.EMU_PER_PT / textfit.WIDTH_SAFETY)


def place_tracker(f, labels, font, extra=(), pt=TRACKER_PT, current_pt=None):
    """Every stage cell is as wide as the longest name (`extra` names included, so the
    appendix stage matches), and the tracker is centred on the slide's centre line. It widens
    to fit its names, narrowing the
    sources line, until it would leave the sources less than SOURCES_MIN or reach the page
    number. -> (size_pt, [cell widths]). Sets f.tracker and f.sources."""
    above = f.sources_above
    if not labels:
        f.tracker = None
        f.sources = above or Box(f.left, f.row.top, f.number.left - GAP, f.row.bottom)
        return pt, []
    mid = f.mid if f.mid is not None else (f.left + f.right) // 2
    reserve = 0 if above is not None else SOURCES_MIN + GAP     # sources above leave the row to the tracker
    cap = 2 * min(mid - (f.left + reserve), f.number.left - GAP - mid)
    wide = max(pt, current_pt or pt)             # any stage may be the lit one
    w = max(_name_w(n, font, wide) for n in list(labels) + list(extra)) + 2 * TRACKER_PAD
    w += w % 2                                  # even, so the halves land on whole EMU
    cells = [w] * len(labels)
    if sum(cells) > cap:
        f.notes.append("tracker: the stage names need %.1fin but only %.1fin fits between the "
                       "sources line and the page number at %dpt; shorten them"
                       % (sum(cells) / EMU_IN, cap / EMU_IN, wide))
    total = sum(cells)
    # a wide tracker leaving the sources under SOURCES_WANT slides right, short of the page number
    shift = 0 if above is not None else max(0, min(f.left + SOURCES_WANT + GAP - (mid - total // 2),
                                                   f.number.left - GAP - (mid + total // 2)))
    f.tracker = Box(mid - total // 2 + shift, f.row.top, mid + total // 2 + shift, f.row.bottom)
    f.sources = above or Box(f.left, f.row.top, f.tracker.left - GAP, f.row.bottom)
    return pt, cells


# ------------------------------------------------------------------ layouts
def _strip(layout, keep_idx):
    """Remove every shape but the title and sources placeholders, and hide the master's shapes."""
    tree = layout.shapes._spTree
    for el in list(tree):
        if el.tag not in SHAPE_TAGS:
            continue
        ph = el.find(".//" + qn("p:ph"))
        if ph is not None and int(ph.get("idx", "0")) in (keep_idx, SOURCES_IDX) and el.tag == qn("p:sp"):
            continue
        tree.remove(el)
    layout._element.set("showMasterSp", "0")


def _title_ph(layout, idx):
    return next(p for p in layout.placeholders if p.placeholder_format.idx == idx)


def _set_title(layout, idx, box):
    ph = _title_ph(layout, idx)
    ph.left, ph.top, ph.width, ph.height = box.left, box.top, box.width, box.height
    body = ph._element.txBody
    if body is not None:
        bp = body.find(qn("a:bodyPr"))
        if bp is not None:
            bp.set("lIns", "0")       # the text, not the box, starts on the guide
            bp.set("rIns", "0")


def _adopt(tree_from, part_from, layout, renumber_from):
    """Move drawn shapes from a scratch slide onto a layout, re-pointing their images."""
    tree = layout.shapes._spTree
    nid = renumber_from
    for el in list(tree_from):
        if el.tag not in SHAPE_TAGS:
            continue
        for e in el.iter():
            for k, v in list(e.attrib.items()):
                if k.startswith("{%s}" % R_NS) and v in part_from.rels:
                    rel = part_from.rels[v]
                    e.set(k, layout.part.relate_to(rel.target_part, rel.reltype))
        for c in el.iter(qn("p:cNvPr")):
            nid += 1
            c.set("id", str(nid))
        tree.append(el)
    return nid


def _slidenum(shape):
    """Turn a one-run text box into a page-number field."""
    p = shape.text_frame.paragraphs[0]
    r = p.runs[0]._r
    fld = deepcopy(r)
    fld.tag = qn("a:fld")
    fld.set("id", "{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}")
    fld.set("type", "slidenum")
    fld.find(qn("a:t")).text = "‹#›"
    r.addprevious(fld)
    p._p.remove(r)


def _draw_tracker(ctx, f, t, labels, lit, size, cells, style, opts=None):
    """The stage names across the centred tracker box; appendix slides show one
    "Appendix" stage, lit, in the same style. `opts` (frame_opts) gives the lit stage's
    size, the tracker font and the frame colour."""
    opts = opts or {}
    colour = colour_of(opts.get("frame_colour"), t)
    current = opts.get("tracker_current_pt") or size
    if lit == APPENDIX:
        labels, lit, cells = ["Appendix"], 0, cells[:1]
    x = f.tracker.left + (f.tracker.width - sum(cells)) // 2     # place_tracker centred it, or moved it right
    for i, (name, w) in enumerate(zip(labels, cells)):
        box = Box(x, f.tracker.top, x + w, f.tracker.bottom)
        x += w
        active = i == lit
        pt = current if active else size
        if style == "bar":
            s = prims.rect(ctx, box, fill=t.light if active else None)
            prims.label(ctx, s, name, pt, t.text, bold=active)
            if active:
                cue = prims.rect(ctx, Box(box.left, box.top, box.right, box.top + CUE_H), fill=colour)
                cue.name = PREFIX + "Tracker cue"
        else:
            s = prims.rect(ctx, box, fill=None)
            prims.label(ctx, s, name, pt, colour, bold=active)
        if opts.get("tracker_font"):
            for p in s.text_frame.paragraphs:
                for r in p.runs:
                    r.font.name = opts["tracker_font"]
        s.name = PREFIX + ("Tracker active" if active else "Tracker")


def _draw_frame(ctx, f, theme, logo, labels, lit, tracker_pt, cells, style="bar", opts=None):
    t = theme
    colour = colour_of((opts or {}).get("frame_colour"), t)
    if f.top_rule is not None:
        s = prims.line(ctx, f.left, f.top_rule, f.right, f.top_rule, color=colour, lw=1.25)
        s.name = PREFIX + "Top divider"
    band = f.band is not None and lit == APPENDIX
    if band:                            # appendix: a full-height strip, "APPENDIX" read bottom-up
        from deckwright.style import deep          # a full-height fill takes the calm tone of a loud colour
        s = prims.rect(ctx, f.band, fill=deep(colour))
        s.name = PREFIX + "Appendix band"
        _band_label(ctx, f.band, opts)
    elif f.bar is not None:
        s = prims.rect(ctx, f.bar, fill=colour)
        s.name = PREFIX + "Title bar"
    if f.bottom_rule is not None:
        s = prims.line(ctx, f.left, f.bottom_rule, f.right, f.bottom_rule, color=t.line, lw=0.75)
        s.name = PREFIX + "Bottom divider"
    if logo is not None and f.logo is not None:
        _, path, crop = logo
        pic = ctx.slide.shapes.add_picture(str(path), f.logo.left, f.logo.top, f.logo.width, f.logo.height)
        if crop:
            pic.crop_left, pic.crop_top, pic.crop_right, pic.crop_bottom = crop
        pic.name = PREFIX + "Logo"
    if f.tracker is not None and lit is not None and not band:   # the executive summary carries no tracker
        _draw_tracker(ctx, f, t, labels, lit, tracker_pt, cells, style, opts)
    s, _ = prims.text(ctx, f.number, "0", size=FURNITURE_PT, color=t.text, align="r", anchor="m")
    s.name = PREFIX + "Slide number"
    _slidenum(s)


def _band_label(ctx, band, opts):
    """"APPENDIX" in white bold caps, rotated to read bottom-up, centred on the band."""
    from pptx.util import Pt
    h = int(1.6 * EMU_IN)
    cx, cy = (band.left + band.right) // 2, (band.top + band.bottom) // 2
    tb = ctx.slide.shapes.add_textbox(cx - h // 2, cy - band.width // 2, h, band.width)
    tb.rotation = 270
    tb.name = PREFIX + "Appendix label"
    tf = tb.text_frame
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.word_wrap = False
    p = tf.paragraphs[0]
    from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
    p.alignment = PP_ALIGN.CENTER
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    r = p.add_run()
    r.text = "APPENDIX"
    r.font.size, r.font.bold = Pt(14), True
    r.font.name = (opts or {}).get("tracker_font") or ctx.theme.font_head
    from pptx.dml.color import RGBColor
    r.font.color.rgb = RGBColor.from_string("FFFFFF")


def make_layouts(prs, src, title_idx, f, theme, labels, logo, states, duplicate_layout, tracker_pt, cells,
                 style="bar", opts=None):
    """One layout per tracker state, each a copy of `src` (the generated base layout).
    `states`: stage indexes, None (nothing lit) and APPENDIX. -> {state: SlideLayout}."""
    out = {}
    for st in states:
        name = "Deck - " + ("overview" if st is None else "Appendix" if st == APPENDIX else labels[st])
        lay = duplicate_layout(prs, src, name)
        _strip(lay, title_idx)
        band = f.band is not None and st == APPENDIX
        _set_title(lay, title_idx, f.band_title if band else f.title)
        if band:                        # the sources start clear of the band, as the content does
            for ph in lay.placeholders:
                if ph.placeholder_format.idx == SOURCES_IDX:
                    ph.width, ph.left = ph.left + ph.width - f.band_content.left, f.band_content.left
        if st is None:                  # no tracker on this layout: the sources run to the page number
            for ph in lay.placeholders:
                if ph.placeholder_format.idx == SOURCES_IDX:
                    ph.width = f.number.left - GAP - ph.left
        scratch = prs.slides.add_slide(lay)
        for ph in list(scratch.placeholders):
            ph._element.getparent().remove(ph._element)
        ctx = prims.Ctx(scratch, theme)
        _draw_frame(ctx, f, theme, logo, labels, st, tracker_pt, cells, style, opts)
        ids = [int(c.get("id")) for c in lay.shapes._spTree.iter(qn("p:cNvPr"))]
        _adopt(scratch.shapes._spTree, scratch.part, lay, max(ids + [1]))
        _drop_slide(prs, scratch)
        out[st] = lay
    return out


def _drop_slide(prs, slide):
    lst = prs.slides._sldIdLst
    for sld in list(lst):
        if prs.part.related_part(sld.rId) is slide.part:
            prs.part.drop_rel(sld.rId)
            lst.remove(sld)
            return


SOURCES_XML = (
    '<p:sp xmlns:p="%s" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
    '<p:nvSpPr><p:cNvPr id="%d" name="Furniture: Sources"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>'
    '<p:nvPr><p:ph type="body" sz="quarter" idx="%d" hasCustomPrompt="1"/></p:nvPr></p:nvSpPr>'
    '<p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm></p:spPr>'
    '<p:txBody><a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0" anchor="ctr"><a:noAutofit/></a:bodyPr>'
    '<a:lstStyle><a:lvl1pPr marL="0" indent="0"><a:buNone/>'
    '<a:defRPr sz="%d" b="0" i="0"><a:solidFill><a:srgbClr val="%s"/></a:solidFill>'
    '<a:latin typeface="+mn-lt"/></a:defRPr></a:lvl1pPr></a:lstStyle>'
    '<a:p><a:r><a:rPr lang="en-US" b="%d" dirty="0"/><a:t>%s</a:t></a:r></a:p></p:txBody></p:sp>')


def add_sources_placeholder(layout, f, theme, opts=None):
    """A real placeholder in the row's left slot (the label as its prompt), so every slide
    has a sources slot to type into even when the outline gives none."""
    from lxml import etree
    from xml.sax.saxutils import escape
    o = opts or frame_opts({})
    ids = [int(c.get("id")) for c in layout.shapes._spTree.iter(qn("p:cNvPr"))]
    b = f.sources
    el = etree.fromstring(SOURCES_XML % (P_NS, max(ids + [1]) + 1, SOURCES_IDX, b.left, b.top,
                                         b.width, b.height, int(o["sources_pt"] * 100),
                                         o["sources_colour"] or theme.text, int(o["sources_label_bold"]),
                                         escape(o["sources_label"])))
    layout.shapes._spTree.append(el)


LINK = re.compile(r"\[([^\]]+)\]\((https?://[^)\s]+)\)|(https?://[^\s;,]+)")


def _link_parts(item):
    """'Euromonitor [Passport](https://...)' -> [(text, url or None), ...]. A markdown link
    shows its text; a bare URL shows itself. Both are clickable."""
    out, at = [], 0
    for m in LINK.finditer(item):
        if m.start() > at:
            out.append((item[at:m.start()], None))
        out.append((m.group(1), m.group(2)) if m.group(1) else (m.group(3), m.group(3)))
        at = m.end()
    if at < len(item):
        out.append((item[at:], None))
    return out


def sources(sl, f, items, theme, opts=None):
    """Fill the slide's sources placeholder (two lines at most). -> (shape, fits).
    Items may carry links as [text](url) or a bare URL; those runs are hyperlinked.
    A slide with no sources keeps the empty placeholder for the team to type into."""
    o = opts or frame_opts({})
    ph = next((p for p in sl.placeholders if p.placeholder_format.idx == SOURCES_IDX), None)
    if ph is None:
        return None, True
    ph.name = PREFIX + "Sources"
    if not items:
        return ph, True
    pt, colour = o["sources_pt"], colour_of(o["sources_colour"], theme, "text")
    parts = [(o["sources_label"], None, o["sources_label_bold"])]
    for i, item in enumerate(items):
        if i:
            parts.append(("; ", None, False))
        parts += [(t, u, False) for t, u in _link_parts(item)]
    txt = "".join(t for t, _, _ in parts)
    fit = textfit.fit(txt, ph.width or f.sources.width, f.sources.height, theme.font_body, pt, pt,
                      max_lines=2)
    tf = ph.text_frame
    tf.text = ""
    p = tf.paragraphs[0]
    for t, url, bold in parts:
        r = p.add_run()
        r.text = t
        r.font.size = prims.Pt(pt)
        r.font.bold = bold
        r.font.color.rgb = prims.rgb(colour)
        if url:
            r.hyperlink.address = url
            r.font.color.rgb = prims.rgb(colour)    # keep the line's colour, not the theme's link blue
    return ph, fit.ok


def palette_boxes(sl, swatches, W):
    """The deck's colours as labelled boxes parked right of the slide (off the page, so they
    never print), one column, in palette order."""
    ctx = prims.Ctx(sl, None)
    for i, hexc in enumerate(swatches):
        box = Box(W + SWATCH_GAP * 2, SWATCH_GAP + i * (SWATCH + SWATCH_GAP),
                  W + SWATCH_GAP * 2 + SWATCH * 2, SWATCH_GAP + i * (SWATCH + SWATCH_GAP) + SWATCH)
        s = prims.rect(ctx, box, fill=hexc)
        prims.label(ctx, s, hexc, FURNITURE_PT, on(hexc))
        s.name = PREFIX + "Palette %d" % (i + 1)


def logo_source(tprs, contract, settings, base, assets):
    """-> (("file", path, crop or None) | None, (w, h) EMU or None, note). The template's
    logo is its image, written to `assets`; the shape itself is never copied."""
    lg = settings.get("logo")
    if lg is False:
        return None, None, None
    if isinstance(lg, str):
        p = Path(lg)
        p = p if p.is_absolute() else Path(base) / p
        if not p.is_file():
            return None, None, "logo '%s' not found; no logo drawn" % lg
        from PIL import Image
        with Image.open(p) as im:
            w, h = im.size
        return ("file", p, None), (int(0.55 * EMU_IN * w / h), int(0.55 * EMU_IN)), None
    sh, _ = _template_logo(tprs, contract, base_layout(contract))
    if sh is None:
        return None, None, "the template has no logo in the top-right band; set `logo:` to add one"
    Path(assets).mkdir(parents=True, exist_ok=True)
    path = Path(assets) / ("logo." + sh.image.ext)
    path.write_bytes(sh.image.blob)
    crop = (sh.crop_left, sh.crop_top, sh.crop_right, sh.crop_bottom)
    return ("file", path, crop if any(crop) else None), (sh.width, sh.height), None
