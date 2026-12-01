"""
prims.py - the drawing primitives every component is built from.

All geometry is contract.Box in EMU; all colour comes from ctx.theme roles; all
text is sized by textfit against the template's real fonts, never below 12pt.
A primitive that cannot honour the spec (text too long, image missing) still
draws and records an issue on ctx, so verify.py can fail the deck with a reason.

Text markup: "\\n" separates paragraphs and **...** marks bold runs, so the outline's
"**Label:** one sentence" bullets carry straight through.
"""

import hashlib
import re
from dataclasses import dataclass, field
from pathlib import Path

from lxml import etree
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt

from deckwright import textfit                             # noqa: E402
from deckwright.contract import Box                   # noqa: E402
from deckwright.regions import GRID                   # noqa: E402
from deckwright.style import lum, on, rgb, tint       # noqa: E402

ALIGN = {"l": PP_ALIGN.LEFT, "left": PP_ALIGN.LEFT, "c": PP_ALIGN.CENTER, "center": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT, "right": PP_ALIGN.RIGHT}
ANCHOR = {"t": MSO_ANCHOR.TOP, "top": MSO_ANCHOR.TOP, "m": MSO_ANCHOR.MIDDLE, "middle": MSO_ANCHOR.MIDDLE, "center": MSO_ANCHOR.MIDDLE, "b": MSO_ANCHOR.BOTTOM, "bottom": MSO_ANCHOR.BOTTOM}
NO_STYLE_TABLE = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"    # "No Style, No Grid"
MARKUP = re.compile(r"(\*\*.+?\*\*|\[\[.+?\]\]|!!.+?!!|\{\{.+?\}\}|\^\^.+?\^\^)")
BULLET_INDENT = int(0.18 * 914400)
PAD = int(0.08 * 914400)                   # inner padding of cards, pills, callouts


@dataclass
class Ctx:
    slide: object
    theme: object
    issues: list = field(default_factory=list)
    where: str = ""
    grid: int = GRID
    base: Path = None                  # the outline's folder: relative image paths start here
    icon_dirs: list = field(default_factory=list)
    icon_cache: Path = None            # the user's own icon folder (icons.CACHE); set by the build
    icons_used: dict = field(default_factory=dict)   # image digest -> item name, THIS slide (a Ctx is per slide)
    icon_unique: bool = False          # no icon repeats on a slide: the build turns it on per region;
                                       # a bare Ctx draws what it is told

    def issue(self, msg):
        self.issues.append("%s: %s" % (self.where, msg) if self.where else msg)


def plain(text):
    return MARKUP.sub(lambda m: m.group(0)[2:-2], str(text))


def link(ctx, run, target):
    """Make `run` jump to the slide whose id is `target`; the build resolves it once every slide exists."""
    links = getattr(ctx, "links", None)
    if links is not None:
        links.append((ctx.slide, run, str(target), ctx.where))


# ---------------------------------------------------------------- text
def _write(tf, text, size, color, font, bold=False, align="l", anchor="t",
           bullet=False, para_gap=0.0, italic=False, margins=0, theme=None):
    tf.clear()
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Emu(margins)
    tf.vertical_anchor = ANCHOR[anchor]
    paras = str(text).split("\n")
    for i, para in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = ALIGN[align]
        if para_gap and i < len(paras) - 1:
            p.space_after = Pt(round(size * para_gap, 1))
        if bullet:
            pPr = p._p.get_or_add_pPr()
            pPr.set("marL", str(BULLET_INDENT))
            pPr.set("indent", str(-BULLET_INDENT))
            etree.SubElement(pPr, qn("a:buFont")).set("typeface", "Arial")
            etree.SubElement(pPr, qn("a:buChar")).set("char", "•")
        for seg in MARKUP.split(para):
            if not seg:
                continue
            is_bold = seg.startswith("**") and seg.endswith("**") and len(seg) > 4
            is_prim = seg.startswith("[[") and seg.endswith("]]") and len(seg) > 4
            is_acc = seg.startswith("!!") and seg.endswith("!!") and len(seg) > 4
            is_big = seg.startswith("{{") and seg.endswith("}}") and len(seg) > 4
            is_cite = seg.startswith("^^") and seg.endswith("^^") and len(seg) > 4

            r = p.add_run()
            r.text = seg[2:-2] if (is_bold or is_prim or is_acc or is_big or is_cite) else seg

            if is_big:
                r.font.size = Pt(textfit.big_size(size))
            elif is_cite:
                r.font.size = Pt(textfit.cite_size(size))
            else:
                r.font.size = Pt(size)

            r.font.bold = False if is_cite else (bold or is_bold or is_prim or is_acc or is_big)
            r.font.italic = italic
            r.font.name = font
            
            if is_prim or is_big:
                r.font.color.rgb = rgb(theme.primary if theme else color)
            elif is_acc:
                r.font.color.rgb = rgb(theme.accent if theme else color)
            else:
                r.font.color.rgb = rgb(color)


def text(ctx, box, content, max_pt=None, min_pt=textfit.MIN_PT, bold=False, color=None,
         align="l", anchor="t", head=False, bullet=False, para_gap=0.0, italic=False,
         size=None, what="text"):
    """A text box sized to fit `box`. Returns (shape, size_pt)."""
    t = ctx.theme
    family = t.font_head if head else t.font_body
    width = box.width - (BULLET_INDENT if bullet else 0)
    if size is None:
        f = textfit.fit(content, width, box.height, family,
                        max_pt or t.sizes["body"], min_pt, bold, para_gap=para_gap, italic=italic)
        size = f.size
        if not f.ok:
            ctx.issue(f.note(what))
    if box.width <= 0 or box.height <= 0:
        # a negative extent corrupts the file for PowerPoint; draw it 1 EMU and report the squeeze
        ctx.issue("%s has no room (%.2f x %.2fin): give its region more space"
                  % (what or "text", box.width / 914400.0, box.height / 914400.0))
    shp = ctx.slide.shapes.add_textbox(box.left, box.top, max(box.width, 1), max(box.height, 1))
    _write(shp.text_frame, content, size, color or t.text, "+mj-lt" if head else "+mn-lt",
           bold, align, anchor, bullet, para_gap, italic, theme=t)
    return shp, size


def set_font(shape, family):
    """Set every run of a text shape in `family` (no-op for None)."""
    if not family:
        return
    for p in shape.text_frame.paragraphs:
        for r in p.runs:
            r.font.name = family


# ---------------------------------------------------------------- shapes
def rect(ctx, box, fill=None, line=None, lw=0.75, radius=0, shape=None):
    kind = shape or (MSO_SHAPE.ROUNDED_RECTANGLE if radius else MSO_SHAPE.RECTANGLE)
    s = ctx.slide.shapes.add_shape(kind, box.left, box.top, max(box.width, 1), max(box.height, 1))
    if radius and kind == MSO_SHAPE.ROUNDED_RECTANGLE:
        s.adjustments[0] = min(0.5, radius / float(max(1, min(box.width, box.height))))
    if fill is None:
        s.fill.background()
    else:
        s.fill.solid()
        s.fill.fore_color.rgb = rgb(fill)
    if line is None:
        s.line.fill.background()
    else:
        s.line.color.rgb = rgb(line)
        s.line.width = Pt(lw)
    s.shadow.inherit = False
    return s


def label(ctx, shape, content, size, color, bold=False, align="c", anchor="m", head=False,
          margins=0):
    """Write text inside an existing shape (pill, badge, header strip)."""
    _write(shape.text_frame, content, size, color, "+mj-lt" if head else "+mn-lt",
           bold, align, anchor, margins=margins, theme=ctx.theme)
    return shape


def line(ctx, x1, y1, x2, y2, color=None, lw=0.75, dash=False, arrow=False):
    c = ctx.slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, x1, y1, x2, y2)
    c.line.color.rgb = rgb(color or ctx.theme.line)
    c.line.width = Pt(lw)
    if dash:
        c.line.dash_style = MSO_LINE_DASH_STYLE.DASH
    if arrow:
        ln = c.line._get_or_add_ln()
        tail = etree.SubElement(ln, qn("a:tailEnd"))
        tail.set("type", "triangle")
        tail.set("w", "med")
        tail.set("len", "med")
    return c


def divider(ctx, box, y=None, color=None, lw=0.75):
    y = box.top if y is None else y
    return line(ctx, box.left, y, box.right, y, color or ctx.theme.line, lw)


def pill(ctx, box, content, fill=None, color=None, max_pt=None, bold=True):
    """Fully rounded label. The text is fitted to the pill's inner width."""
    t = ctx.theme
    fill = fill or t.primary
    s = rect(ctx, box, fill=fill, radius=box.height)
    inner = box.width - box.height          # the rounded ends take half a height each
    f = textfit.fit(plain(content), inner, box.height, t.font_body, max_pt or t.sizes["body"],
                    textfit.MIN_PT, bold, max_lines=1)
    if not f.ok:
        ctx.issue(f.note("pill '%s'" % plain(content)))
    return label(ctx, s, content, f.size, color or on(fill, t.text), bold)


def badge(ctx, cx, cy, d, content, fill=None, color=None, size=None):
    """Numbered circle centred on (cx, cy)."""
    t = ctx.theme
    fill = fill or t.accent
    s = rect(ctx, Box(cx - d // 2, cy - d // 2, cx + d // 2, cy + d // 2), fill=fill,
             shape=MSO_SHAPE.OVAL)
    size = size or max(textfit.MIN_PT, min(t.sizes["head"], int(d / 12700 * 0.5)))
    return label(ctx, s, content, size, color or on(fill, t.text), bold=True)


def harvey(ctx, cx, cy, d, level, color=None, bg="FFFFFF"):
    """Harvey ball centred on (cx, cy): 0 empty .. 4 full, quarters filled clockwise from 12."""
    color = color or ctx.theme.primary
    level = max(0, min(4, int(round(level))))
    box = Box(cx - d // 2, cy - d // 2, cx - d // 2 + d, cy - d // 2 + d)
    base = rect(ctx, box, fill=color if level == 4 else bg, line=color, lw=1.0, shape=MSO_SHAPE.OVAL)
    if 0 < level < 4:
        pie = rect(ctx, box, fill=color, shape=MSO_SHAPE.PIE)
        # python-pptx scales by 1e5, DrawingML angles are 60000ths of a degree: 0.6 per degree
        pie.adjustments[0] = 270 * 0.6
        pie.adjustments[1] = ((270 + 90 * level) % 360) * 0.6
    return base


def tick(ctx, cx, cy, d, yes, color=None):
    """A drawn tick (yes) or dash (no), independent of the fonts on the viewing machine."""
    t = ctx.theme
    color = color or (t.primary if yes else t.muted)
    lw = max(1.5, d / 12700 / 9)
    if yes:
        pts = [(cx - d * 0.40, cy + d * 0.02), (cx - d * 0.12, cy + d * 0.30), (cx + d * 0.42, cy - d * 0.30)]
        for (x1, y1), (x2, y2) in zip(pts, pts[1:]):
            line(ctx, int(x1), int(y1), int(x2), int(y2), color=color, lw=lw)
    else:
        line(ctx, int(cx - d * 0.25), cy, int(cx + d * 0.25), cy, color=color, lw=lw)


def card(ctx, box, title, body=None, fill=None, header_fill=None, title_pt=None, body_pt=None,
         bullet=False, para_gap=0.3):
    """Tinted-header card: a coloured title strip over a pale body. Returns the body Box.

    title_pt / body_pt let a row of cards share one size (textfit.common_size)."""
    t = ctx.theme
    header_fill = header_fill or t.primary
    fill = t.light if fill is None else fill
    tsize = title_pt or t.sizes["head"]
    tf = textfit.fit(plain(title), box.width - 2 * PAD, box.height // 2, t.font_head, tsize,
                     textfit.MIN_PT, True)
    if not tf.ok:
        ctx.issue(tf.note("card title '%s'" % plain(title)))
    head_h = tf.height_emu + 2 * PAD
    head = Box(box.left, box.top, box.right, box.top + head_h)
    label(ctx, rect(ctx, head, fill=header_fill), title, tf.size, on(header_fill, t.text),
          bold=True, align="l", head=True, margins=PAD)
    body_box = Box(box.left, head.bottom, box.right, box.bottom)
    if fill:
        rect(ctx, body_box, fill=fill)
    inner = Box(body_box.left + PAD, body_box.top + PAD, body_box.right - PAD, body_box.bottom - PAD)
    if body:
        text(ctx, inner, body, max_pt=body_pt or t.sizes["body"], size=body_pt, bullet=bullet,
             para_gap=para_gap, what="card '%s'" % plain(title))
    return inner


def callout(ctx, box, content, color=None, max_pt=None, bold=False):
    """Accent bar + pale accent fill: the one sentence the reader must not miss."""
    t = ctx.theme
    color = color or t.accent
    rect(ctx, box, fill=tint(color, 0.88))
    bar = int(0.06 * 914400)
    rect(ctx, Box(box.left, box.top, box.left + bar, box.bottom), fill=color)
    inner = Box(box.left + bar + PAD, box.top + PAD // 2, box.right - PAD, box.bottom - PAD // 2)
    return text(ctx, inner, content, max_pt=max_pt or t.sizes["body"], bold=bold, anchor="m",
                what="callout")


# ---------------------------------------------------------------- table
def _cell_borders(cell, color, bottom=True, top=False, lw_emu=9525):
    tcPr = cell._tc.get_or_add_tcPr()
    for tag in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
        for old in tcPr.findall(qn(tag)):
            tcPr.remove(old)
    for i, (tag, on_) in enumerate((("a:lnL", False), ("a:lnR", False),
                                    ("a:lnT", top), ("a:lnB", bottom))):
        ln = etree.Element(qn(tag))
        if on_:
            ln.set("w", str(lw_emu))
            sf = etree.SubElement(ln, qn("a:solidFill"))
            etree.SubElement(sf, qn("a:srgbClr")).set("val", color)
        else:
            ln.set("w", "0")
            etree.SubElement(ln, qn("a:noFill"))
        tcPr.insert(i, ln)


def table(ctx, box, header, rows, col_weights=None, header_fill=None, zebra=True,
          highlight_row=None, highlight_col=None, align=None, max_pt=None, first_col_bold=True,
          highlight_fill=None, min_h=0, margin=None):
    """Native table filling `box`: tinted header, hairline row rules, optional highlight.

    Text size is the largest at which every row fits; spare height is shared out
    evenly so the table fills its region. `highlight_fill` replaces the pale accent tint
    (a dark fill makes the text white); `min_h` is a floor on body-row height (room for a
    drawn mark such as a Harvey ball). Returns the graphic frame."""
    t = ctx.theme
    header_fill = header_fill or t.primary
    n_rows, n_cols = len(rows) + 1, len(header)
    weights = col_weights or [1] * n_cols
    total_w = float(sum(weights))
    widths = [int(box.width * w / total_w) for w in weights]
    widths[-1] = box.width - sum(widths[:-1])
    margin = int(0.05 * 914400) if margin is None else int(margin)
    grid_ = [list(map(str, header))] + [[str(c) for c in r] for r in rows]

    def heights(size):
        lh = textfit.line_height_pt(t.font_body, size) * textfit.EMU_PER_PT
        out = []
        for r in grid_:
            n = max(len(textfit.wrap(plain(c), w - 2 * margin, t.font_body, size, True)) or 1
                    for c, w in zip(r, widths))
            out.append(max(int(n * lh + 2 * margin), min_h if out else 0))
        return out

    def any_word_breaks(sz):
        for r_idx, r in enumerate(grid_):
            hl_row = (highlight_row is not None and r_idx == highlight_row + 1)
            for c_idx, (c, w) in enumerate(zip(r, widths)):
                limit = (w - 2 * margin) / textfit.EMU_PER_PT * textfit.WIDTH_SAFETY
                is_bold = (r_idx == 0) or (first_col_bold and c_idx == 0) or hl_row
                for word in plain(c).replace("\n", " ").split():
                    if textfit.width_pt(word, t.font_body, sz, is_bold) > limit:
                        return True
        return False

    size = float(max_pt or t.sizes["body"])
    min_sz = 7.5 if n_rows > 7 else 10.0
    hs = heights(size)
    while (sum(hs) > box.height or any_word_breaks(size)) and size > min_sz:
        size -= 0.5
        hs = heights(size)
    if sum(hs) > box.height:
        ctx.issue("table does not fit at %gpt: %d rows need %.2fin, the region has %.2fin"
                  % (size, len(rows), sum(hs) / 914400, box.height / 914400))
    spare = max(0, box.height - sum(hs))
    if n_rows > 1:                         # spare goes to the body rows, not the header
        hs = [hs[0]] + [h + spare // (n_rows - 1) for h in hs[1:]]

    gf = ctx.slide.shapes.add_table(n_rows, n_cols, box.left, box.top, box.width, sum(hs))
    tbl = gf.table
    style = gf._element.graphic.graphicData.tbl.tblPr.find(qn("a:tableStyleId"))
    if style is not None:
        style.text = NO_STYLE_TABLE
    tbl.first_row, tbl.horz_banding = True, False
    for j, w in enumerate(widths):
        tbl.columns[j].width = w
    for i, h in enumerate(hs):
        tbl.rows[i].height = h
    for i, r in enumerate(grid_):
        for j, val in enumerate(r):
            cell = tbl.cell(i, j)
            cell.margin_left = cell.margin_right = cell.margin_top = cell.margin_bottom = margin
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            hl = (highlight_row is not None and i == highlight_row + 1) or \
                 (highlight_col is not None and j == highlight_col and i > 0)
            if i == 0:
                fill = header_fill
            elif hl:
                fill = highlight_fill or tint(t.accent, 0.82)
            elif zebra and i % 2 == 0:
                fill = tint(t.light, 0.4)
            else:
                fill = "FFFFFF"
            cell.fill.solid()
            cell.fill.fore_color.rgb = rgb(fill)
            a = (align[j] if align else ("l" if j == 0 else "c"))
            _write(cell.text_frame, val, size, on(fill, t.text), "+mn-lt",
                   bold=(i == 0) or (first_col_bold and j == 0) or hl, align=a, anchor="m",
                   margins=margin, theme=t)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            _cell_borders(cell, t.line, bottom=True)
    return gf


# ---------------------------------------------------------------- images
def _placeholder(ctx, box, name, what):
    s = rect(ctx, box, fill=tint(ctx.theme.muted, 0.85), line=ctx.theme.muted, lw=0.75)
    s.line.dash_style = MSO_LINE_DASH_STYLE.DASH
    label(ctx, s, "%s: %s" % (what, name), textfit.MIN_PT, ctx.theme.text)
    ctx.issue("%s '%s' not found; placeholder drawn" % (what, name))
    return s


def resolve(ctx, name, dirs=()):
    """An input's file: as given, relative to the outline, or <dir>/<name>.png in `dirs`."""
    p = Path(str(name))
    cands = [p] if p.is_absolute() else ([ctx.base / p] if ctx.base else []) + [p]
    for d in dirs:
        cands += [Path(d) / (p.name if p.suffix else p.name + ext) for ext in ("", ".png", ".jpg")]
    return next((c for c in cands if c.is_file()), None)


def image(ctx, box, path, mode="cover", focus=(0.5, 0.5)):
    """Picture filling `box`. cover: crop to the box's aspect around `focus` ((fx, fy) in
    0-1); contain: letterbox inside the box. `path` is a local file. A missing file draws
    a placeholder and records an issue."""
    p = resolve(ctx, path)
    if p is None:
        return _placeholder(ctx, box, Path(str(path)).name, "image")
    from PIL import Image
    with Image.open(p) as im:
        iw, ih = im.size
    ia, ba = iw / float(ih), box.width / float(box.height)
    if mode == "contain":
        if ia > ba:
            w, h = box.width, int(box.width / ia)
        else:
            w, h = int(box.height * ia), box.height
        x, y = box.left + (box.width - w) // 2, box.top + (box.height - h) // 2
        return ctx.slide.shapes.add_picture(str(p), x, y, w, h)
    pic = ctx.slide.shapes.add_picture(str(p), box.left, box.top, box.width, box.height)
    fx, fy = focus
    if ia > ba:                       # too wide: crop the sides
        vis = ba / ia
        left = min(max(fx - vis / 2, 0.0), 1 - vis)
        pic.crop_left, pic.crop_right = left, 1 - vis - left
    elif ia < ba:                     # too tall: crop top and bottom
        vis = ia / ba
        top = min(max(fy - vis / 2, 0.0), 1 - vis)
        pic.crop_top, pic.crop_bottom = top, 1 - vis - top
    return pic


def find_icon(ctx, name):
    """The local file behind an icon name: a file, a `deck: icons:` folder, then the
    user's icon folder (icons.CACHE). Or None. Nothing is downloaded."""
    p = resolve(ctx, name, ctx.icon_dirs)
    if p is not None:
        return p
    from deckwright import icons                                    # noqa: PLC0415
    return icons.cached(name, ctx.icon_cache)


IMG_EXT = (".png", ".jpg", ".jpeg")
_DIGESTS = {}


def _digest(p):
    """SHA-1 of an icon file's bytes (two names can hold the same picture), or None."""
    try:
        st = p.stat()
        key = (str(p), st.st_mtime_ns, st.st_size)
        if key not in _DIGESTS:
            _DIGESTS[key] = hashlib.sha1(p.read_bytes()).hexdigest()
        return _DIGESTS[key]
    except OSError:
        return None


def _pick_distinct(ctx, name, p):
    """(file, clash): the icon to draw for `name` so that no picture repeats on this slide.
    `p` is what `name` resolved to. If its picture is already on the slide, the other
    search words for the name (stand-ins, simpler words) are tried among the local files.
    A repeat that the outline asks for by file name is drawn as asked, with an issue.
    (None, first) means no distinct icon was found; `first` already has the picture."""
    used = ctx.icons_used
    h = _digest(p)
    if h is None or h not in used:
        if h is not None:
            used[h] = str(name)
        return p, None
    first = used[h]
    if Path(str(name)).suffix.lower() in IMG_EXT:
        ctx.issue("icon file '%s' is drawn twice on this slide (also for '%s'); drawn as asked"
                  % (name, first))
        return p, None
    from deckwright import icons                                        # noqa: PLC0415
    me = " ".join(str(name).lower().split())
    for v in (v for v in icons.query_variants(name) if v != me):
        q = find_icon(ctx, v)
        if q is not None and q.suffix.lower() in IMG_EXT and _digest(q) not in (None, *used):
            used[_digest(q)] = str(name)
            return q, None
    return None, first


def icon(ctx, box, name, color=None, backing=None):
    """An icon letterboxed into a square slot. `name` is a file or a word (see find_icon);
    a word with no local file draws a lettered disc in `color` and records an issue.

    No picture repeats on a slide: a word whose icon is already on the slide gets another
    one (see _pick_distinct); when none is found the lettered disc is drawn with an issue.
    The build sets ctx.icon_unique per region.

    Icons keep their own colours. An icon asked for in a light `color` sits on a dark
    fill, so it gets a white disc behind it to stay legible; `backing` True / False forces
    that disc on or off."""
    side = min(box.width, box.height)
    sq = Box(box.left + (box.width - side) // 2, box.top + (box.height - side) // 2,
             box.left + (box.width - side) // 2 + side, box.top + (box.height - side) // 2 + side)
    fill = color or ctx.theme.secondary
    p = find_icon(ctx, name)
    clash = None
    if p is not None and ctx.icon_unique and p.suffix.lower() in IMG_EXT:
        p, clash = _pick_distinct(ctx, name, p)
    if p is not None and p.suffix.lower() in IMG_EXT:
        if backing if backing is not None else (color is not None and lum(color) >= 0.55):
            rect(ctx, sq, fill="FFFFFF", shape=MSO_SHAPE.OVAL)
            k = int(side * 0.17)
            sq = Box(sq.left + k, sq.top + k, sq.right - k, sq.bottom - k)
        return image(ctx, sq, p, mode="contain")
    s = rect(ctx, sq, fill=fill, shape=MSO_SHAPE.OVAL)
    letter = (Path(str(name)).stem or "?")[:1].upper()
    label(ctx, s, letter, max(textfit.MIN_PT, int(side / 12700 * 0.45)), on(fill), bold=True)
    if clash:
        ctx.issue("icon '%s' repeats the icon already on this slide for '%s' and no distinct one "
                  "was found; lettered disc drawn (give it an `icon:` of its own)" % (name, clash))
    else:
        ctx.issue("icon '%s' has no local file; lettered disc drawn" % name)
    return s
