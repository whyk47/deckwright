#!/usr/bin/env python
"""contract.py - read a deck template into the contract every component draws against.

    deckwright contract <template.pptx> [--json out.json] [--master N]

The contract is what the template decides and the content never may:

* the CONTENT BOX per layout - from the template's own guides (layout, then
  master, then presentation), falling back to the furniture when a template
  has no guides. Furniture overrides a guide at the bottom (a guide below the
  sources line would cover the citation) and at the sides (a full-height
  APPENDIX bar); at the top the guide stands, since top shapes can be bands;
* the FURNITURE slots - title, sources line, page number, logo, and the
  section tracker (a table on the layout whose highlighted cell names the
  section that layout belongs to);
* the PALETTE - the off-screen squares on the master, nearest column first,
  top to bottom; the theme colours only when a master has no squares;
* the theme FONTS.

Tracker cells may carry any names, so the build renames them; the highlight is what
ties a layout to a section position.
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from collections import Counter
from dataclasses import asdict, dataclass, field
from pathlib import Path

from pptx import Presentation
from pptx.enum.dml import MSO_COLOR_TYPE, MSO_FILL, MSO_THEME_COLOR
from pptx.enum.shapes import MSO_SHAPE_TYPE, PP_PLACEHOLDER
from pptx.opc.constants import RELATIONSHIP_TYPE as RT

EMU_IN = 914400
P15 = "{http://schemas.microsoft.com/office/powerpoint/2012/main}"
GUIDE_UNIT = 1587.5            # p15:guide pos is in 1/8 pt; 12700 EMU per pt
CENTRE_TOL = int(0.06 * EMU_IN)
HALF_GRID = int(0.125 * EMU_IN)
DEFAULT_SIDE = int(0.37 * EMU_IN)   # side guide used when a template has none

THEME_SLOT = {
    MSO_THEME_COLOR.BACKGROUND_1: "lt1", MSO_THEME_COLOR.LIGHT_1: "lt1",
    MSO_THEME_COLOR.TEXT_1: "dk1", MSO_THEME_COLOR.DARK_1: "dk1",
    MSO_THEME_COLOR.BACKGROUND_2: "lt2", MSO_THEME_COLOR.LIGHT_2: "lt2",
    MSO_THEME_COLOR.TEXT_2: "dk2", MSO_THEME_COLOR.DARK_2: "dk2",
    MSO_THEME_COLOR.ACCENT_1: "accent1", MSO_THEME_COLOR.ACCENT_2: "accent2",
    MSO_THEME_COLOR.ACCENT_3: "accent3", MSO_THEME_COLOR.ACCENT_4: "accent4",
    MSO_THEME_COLOR.ACCENT_5: "accent5", MSO_THEME_COLOR.ACCENT_6: "accent6",
    MSO_THEME_COLOR.HYPERLINK: "hlink", MSO_THEME_COLOR.FOLLOWED_HYPERLINK: "folHlink",
}
CLR_RE = re.compile(
    r"<a:(dk1|lt1|dk2|lt2|accent[1-6]|hlink|folHlink)>.*?"
    r"(?:<a:srgbClr val=\"([0-9A-Fa-f]{6})\"|<a:sysClr[^>]*lastClr=\"([0-9A-Fa-f]{6})\")",
    re.S,
)
FONT_RE = re.compile(r"<a:(majorFont|minorFont)>\s*<a:latin typeface=\"([^\"]*)\"", re.S)

# Name keywords -> role, used only when a layout's tracker cannot say.
ROLE_WORDS = [
    ("appendix", ("appendix", "reference")),
    ("exec_summary", ("exec", "executive", "summary")),
    ("divider", ("divider", "custom layout", "title slide")),
    ("impact", ("impact", "implementation", "financial")),
    ("recommendation", ("solution", "recommendation")),
    ("insight", ("insight", "analysis", "diagnosis", "landscape", "section header")),
]


# ------------------------------------------------------------------ records
@dataclass
class Box:
    left: int
    top: int
    right: int
    bottom: int

    @property
    def width(self) -> int:
        return self.right - self.left

    @property
    def height(self) -> int:
        return self.bottom - self.top

    def inches(self) -> str:
        return "x %.2f-%.2f  y %.2f-%.2f" % (self.left / EMU_IN, self.right / EMU_IN,
                                             self.top / EMU_IN, self.bottom / EMU_IN)


@dataclass
class Tracker:
    shape: str
    cells: list[str]
    highlight: int | None       # index into cells, None when no cell stands out
    box: Box
    on_slide: bool
    highlight_by: str | None = None   # the cue that marks it: fill | bold | color | border


@dataclass
class LayoutInfo:
    name: str
    master: int
    index: int
    role: str                   # exec_summary | insight | recommendation | impact | appendix | divider | other
    content: Box
    content_source: dict        # edge -> "guide:layout" | "guide:master" | "furniture" | "default"
    title: str | None = None    # placeholder kind that carries the topic sentence
    title_idx: int | None = None
    sources_idx: int | None = None
    number: str | None = None   # "placeholder" | "textbox" | None
    logo: bool = False
    tracker: Tracker | None = None
    notes: list[str] = field(default_factory=list)


@dataclass
class MasterInfo:
    index: int
    theme: dict                 # slot -> hex
    fonts: dict                 # major / minor
    palette: list[str]          # hex, contract order
    palette_source: str         # "offscreen" | "theme"
    layouts: list[LayoutInfo]


@dataclass
class Contract:
    path: str
    width: int
    height: int
    default_master: int
    masters: list[MasterInfo]

    @property
    def master(self) -> MasterInfo:
        return self.masters[self.default_master]

    def layout(self, name: str, master: int | None = None) -> LayoutInfo:
        m = self.masters[self.default_master if master is None else master]
        for li in m.layouts:
            if li.name.strip().lower() == name.strip().lower():
                return li
        raise KeyError(f"no layout named {name!r} on master {m.index}")

    def tracker_families(self, master: int | None = None) -> list[list[LayoutInfo]]:
        """Section layouts grouped by tracker (same cells = same family), each family
        ordered by highlighted position, one layout per position (the first in the master).
        A reused master can carry several families."""
        m = self.masters[self.default_master if master is None else master]
        groups: dict[tuple, dict[int, LayoutInfo]] = {}
        for li in m.layouts:
            if li.tracker and li.tracker.highlight is not None:
                groups.setdefault(tuple(li.tracker.cells), {}).setdefault(li.tracker.highlight, li)
        return [[pos[k] for k in sorted(pos)] for pos in groups.values()]

    def section_layouts(self, master: int | None = None, n: int | None = None) -> list[LayoutInfo]:
        """The tracker family to build with, ordered by highlighted cell.

        With `n` sections: the family whose tracker has at least n cells and the fewest
        spare, then the most positions covered by a layout. Without: the widest coverage."""
        fams = self.tracker_families(master)
        if not fams:
            return []
        if n:
            fit = [f for f in fams if len(f[0].tracker.cells) >= n]
            if fit:
                return min(fit, key=lambda f: (len(f[0].tracker.cells) - n, -len(f)))
        return max(fams, key=len)

    def by_role(self, role: str, master: int | None = None) -> list[LayoutInfo]:
        m = self.masters[self.default_master if master is None else master]
        return [li for li in m.layouts if li.role == role]

    def to_dict(self) -> dict:
        return asdict(self)


# ------------------------------------------------------------------- colour
def _hex_mix(hexc: str, brightness: float) -> str:
    r, g, b = (int(hexc[i:i + 2], 16) for i in (0, 2, 4))
    if brightness > 0:
        r, g, b = (int(round(c + (255 - c) * brightness)) for c in (r, g, b))
    elif brightness < 0:
        r, g, b = (int(round(c * (1 + brightness))) for c in (r, g, b))
    return "%02X%02X%02X" % (r, g, b)


def resolve_color(color_format, theme: dict) -> str | None:
    """A python-pptx ColorFormat as hex, following theme references."""
    try:
        kind = color_format.type
    except Exception:
        return None
    if kind == MSO_COLOR_TYPE.RGB:
        return str(color_format.rgb)
    if kind == MSO_COLOR_TYPE.SCHEME:
        slot = THEME_SLOT.get(color_format.theme_color)
        base = theme.get(slot) if slot else None
        if base is None:
            return None
        try:
            return _hex_mix(base, color_format.brightness or 0.0)
        except Exception:
            return base
    return None


def fill_hex(shape_or_cell, theme: dict) -> str | None:
    try:
        f = shape_or_cell.fill
        if f.type != MSO_FILL.SOLID:
            return None
        return resolve_color(f.fore_color, theme)
    except Exception:
        return None


def luminance(hexc: str) -> float:
    r, g, b = (int(hexc[i:i + 2], 16) / 255 for i in (0, 2, 4))
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def read_theme(master) -> tuple[dict, dict]:
    try:
        xml = master.part.part_related_by(RT.THEME).blob.decode("utf-8", "replace")
    except (KeyError, AttributeError):
        return {}, {}
    theme: dict[str, str] = {}
    for key, srgb, sysc in CLR_RE.findall(xml):
        val = (srgb or sysc).upper()
        if val and key not in theme:
            theme[key] = val
    fonts = {("major" if k == "majorFont" else "minor"): v for k, v in FONT_RE.findall(xml)}
    return theme, fonts


def offscreen_palette(master, W: int, theme: dict) -> list[str]:
    """Squares parked left or right of the slide: the deck's colour order."""
    cols: dict[int, list[tuple[int, str]]] = {}
    for sh in master.shapes:
        if sh.left is None or sh.width is None or sh.shape_type != MSO_SHAPE_TYPE.AUTO_SHAPE:
            continue
        outside = sh.left + sh.width <= 0 or sh.left >= W
        squareish = sh.height and 0.6 < sh.width / sh.height < 1.6
        if not (outside and squareish):
            continue
        hexc = fill_hex(sh, theme)
        if hexc is None:
            continue
        dist = -(sh.left + sh.width) if sh.left < 0 else sh.left - W
        cols.setdefault(round(dist / (0.2 * EMU_IN)), []).append((sh.top, hexc))
    out: list[str] = []
    for key in sorted(cols):
        for _, hexc in sorted(cols[key]):
            if hexc not in out:
                out.append(hexc)
    return out


# ------------------------------------------------------------------- guides
def guides_of(element) -> tuple[list[int], list[int]]:
    vs, hs = [], []
    for g in element.iter(P15 + "guide"):
        pos = int(round(int(g.get("pos", "0")) * GUIDE_UNIT))
        (hs if g.get("orient") == "horz" else vs).append(pos)
    return vs, hs


def edges_from_guides(vs, hs, W, H) -> dict:
    vs = [v for v in vs if abs(v - W // 2) > CENTRE_TOL]
    hs = [h for h in hs if abs(h - H // 2) > CENTRE_TOL]
    out = {}
    left = [v for v in vs if 0 < v < W / 3]
    right = [v for v in vs if 2 * W / 3 < v < W]
    top = [h for h in hs if 0 < h < H / 2]
    bottom = [h for h in hs if H / 2 < h < H]
    if left:
        out["left"] = min(left)
    if right:
        out["right"] = max(right)
    if top:
        out["top"] = max(top)
    if bottom:
        out["bottom"] = min(bottom)
    return out


def furniture_edges(layout, W, H) -> dict:
    """Top / bottom from the layout's own furniture, half a grid clear."""
    tops, bottoms, lefts, rights = [], [], [], []
    for sh in layout.shapes:
        if sh.top is None or sh.height is None or sh.width is None:
            continue
        if _ph_type(sh) == PP_PLACEHOLDER.SLIDE_NUMBER:
            continue            # wide box, small right-aligned text: not a boundary
        if sh.width <= 0 or sh.top >= H or sh.top + sh.height <= 0:
            continue
        if sh.height > H * 0.5 and sh.width < W * 0.1 and sh.top < H * 0.2:
            # a full-height side bar (the APPENDIX strip) bounds content on its side
            if sh.left <= W * 0.05:
                lefts.append(sh.left + sh.width)
            elif sh.left + sh.width >= W * 0.95:
                rights.append(sh.left)
            continue
        if sh.height > H * 0.5 or sh.width > W * 1.02 and sh.height > H * 0.5:
            continue
        mid = sh.top + sh.height / 2
        if mid < H * 0.25:
            tops.append(sh.top + max(sh.height, 0))
        elif mid > H * 0.8:
            bottoms.append(sh.top)
    out = {}
    if tops:
        out["top"] = max(tops) + HALF_GRID
    if bottoms:
        out["bottom"] = min(bottoms) - HALF_GRID
    if lefts:
        out["left"] = max(lefts) + HALF_GRID
    if rights:
        out["right"] = min(rights) - HALF_GRID
    return out


# ---------------------------------------------------------------- furniture
def _ph_type(sh):
    try:
        return sh.placeholder_format.type if sh.is_placeholder else None
    except Exception:
        return None


def read_tracker(layout, W, H, theme) -> Tracker | None:
    tables = [sh for sh in layout.shapes if sh.has_table and sh.top is not None
              and (sh.top > H * 0.8 or sh.top < H * 0.12)]
    if not tables:
        return None
    t = max(tables, key=lambda s: s.width)
    cells, fills, cues = [], [], {"bold": [], "color": [], "border": []}
    for row in t.table.rows:
        for c in row.cells:
            text = c.text.strip().replace("\n", " ")
            if not text:
                continue
            cells.append(text)
            fills.append(fill_hex(c, theme))
            xml = c._tc.xml
            cues["bold"].append(bool(re.search(r'<a:rPr[^>]*\bb="1"', xml)))
            clr = re.search(r"<a:rPr[^>]*>\s*<a:solidFill>\s*<a:(srgbClr|schemeClr) val=\"(\w+)\"", xml)
            cues["color"].append(clr.group(2) if clr else None)
            cues["border"].append(tuple(re.findall(
                r"<a:ln[TB]\b[^>]*>\s*<a:solidFill>\s*<a:\w+Clr val=\"(\w+)\"", xml)))
    if not cells:
        return None
    # The highlight is the one coloured cell; white or no fill is the default.
    coloured = [i for i, f in enumerate(fills) if f is not None and luminance(f) < 0.985]
    common = Counter(fills[i] for i in coloured).most_common()
    highlight = coloured[0] if len(coloured) == 1 else None
    if highlight is None and len(coloured) > 1 and len(common) > 1 and common[-1][1] == 1:
        odd = common[-1][0]
        highlight = next(i for i in coloured if fills[i] == odd)
    by = "fill" if highlight is not None else None
    # Some templates mark the section with text alone (for example one bold cell),
    # so fall back to whichever cue singles out exactly one cell.
    for cue in ("bold", "color", "border"):
        if highlight is not None or len(cells) < 2:
            break
        vals = cues[cue]
        counts = Counter(vals)
        if len(counts) == 2 and min(counts.values()) == 1:
            # With two cells both values occur once: the marked one is the cell that
            # has the cue (bold, a colour, a border), not the plain one.
            odd = min(counts, key=lambda v: (counts[v], not v))
            highlight, by = vals.index(odd), cue
    box = Box(t.left, t.top, t.left + t.width, t.top + t.height)
    return Tracker(t.name, cells, highlight, box, on_slide=t.top < H, highlight_by=by)


def role_of(name: str, tracker: Tracker | None) -> str:
    probe = [name.lower()]
    if tracker and tracker.highlight is not None:
        probe.insert(0, tracker.cells[tracker.highlight].lower())
    for text in probe:
        for role, words in ROLE_WORDS:
            if any(re.search(r"(?<![a-z])" + re.escape(w) + r"s?(?![a-z])", text) for w in words):
                return role
    if tracker and tracker.highlight is not None:
        return "section"        # a custom-named section: position, not keyword
    return "other"


def read_layout(layout, mi, li, W, H, theme, master_guides, prs_guides) -> LayoutInfo:
    notes: list[str] = []
    edges, source = {}, {}
    # Layout and master guides are the designer's; presentation guides are
    # whatever someone last dragged in slide view, so they rank below furniture.
    for label, (vs, hs) in (("guide:layout", guides_of(layout._element)),
                            ("guide:master", master_guides)):
        for k, v in edges_from_guides(vs, hs, W, H).items():
            if k not in edges:
                edges[k], source[k] = v, label
    furn = furniture_edges(layout, W, H)
    for k in ("top", "bottom"):
        if k not in edges and k in furn:
            edges[k], source[k] = furn[k], "furniture"
        elif k in edges and k in furn:
            clash = edges[k] < furn[k] - HALF_GRID if k == "top" else edges[k] > furn[k] + HALF_GRID
            if clash and k == "bottom":
                # the sources line and tracker are furniture: content drawn to a guide
                # below them would cover the citation
                notes.append(f"bottom guide overlaps the furniture by "
                             f"{abs(edges[k] - furn[k]) / EMU_IN:.2f}in; furniture wins")
                edges[k], source[k] = furn[k], "furniture"
            elif clash:
                # top-area shapes can be decorative bands, not a boundary: keep the guide
                notes.append(f"top guide overlaps the furniture by "
                             f"{abs(edges[k] - furn[k]) / EMU_IN:.2f}in; guide kept")
    for k in ("left", "right"):
        if k in furn and (k not in edges or (edges[k] < furn[k] if k == "left" else edges[k] > furn[k])):
            if k in edges:
                notes.append(f"{k} guide falls inside a side bar; furniture wins")
            edges[k], source[k] = furn[k], "furniture"
    for k, v in edges_from_guides(*prs_guides, W, H).items():
        if k not in edges:
            edges[k], source[k] = v, "guide:presentation"
    defaults = {"left": DEFAULT_SIDE, "right": W - DEFAULT_SIDE,
                "top": int(1.15 * EMU_IN), "bottom": int(6.86 * EMU_IN)}
    for k, v in defaults.items():
        if k not in edges:
            edges[k], source[k] = v, "default"
    content = Box(edges["left"], edges["top"], edges["right"], edges["bottom"])

    tracker = read_tracker(layout, W, H, theme)
    info = LayoutInfo(layout.name, mi, li, role_of(layout.name, tracker), content, source,
                      tracker=tracker, notes=notes)

    title_kinds = (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE,
                   PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.SUBTITLE)
    titles, sources = [], []
    for sh in layout.placeholders:
        kind = _ph_type(sh)
        if sh.top is None or sh.width is None:
            continue
        if kind in title_kinds and sh.top < EMU_IN and sh.width > 5 * EMU_IN:
            titles.append(sh)
        if kind == PP_PLACEHOLDER.BODY and sh.top + sh.height / 2 > H * 0.85 and sh.width > 2 * EMU_IN:
            sources.append(sh)
        if kind == PP_PLACEHOLDER.SLIDE_NUMBER:
            info.number = "placeholder"
    if titles:
        t = min(titles, key=lambda s: s.top)
        info.title, info.title_idx = str(_ph_type(t)).split()[0].lower(), t.placeholder_format.idx
    if sources:
        info.sources_idx = min(sources, key=lambda s: s.left).placeholder_format.idx
    if info.number is None and any("slide number" in sh.name.lower() for sh in layout.shapes):
        info.number = "textbox"
    info.logo = any(sh.shape_type == MSO_SHAPE_TYPE.PICTURE and sh.top is not None
                    and sh.top < EMU_IN and sh.left > W / 2 and sh.height < 1.2 * EMU_IN
                    for sh in layout.shapes)
    full_bleed = any(sh.shape_type == MSO_SHAPE_TYPE.PICTURE and sh.width and sh.width >= W * 0.95
                     and sh.height >= H * 0.9 for sh in layout.shapes)
    if full_bleed and info.role in ("other", "insight"):
        info.role = "divider"
    if tracker and not tracker.on_slide:
        notes.append("tracker table sits below the slide (not visible)")
    if info.title is None and info.role != "divider":
        notes.append("no title placeholder found")
    return info


# ------------------------------------------------------------------- reader
def read_contract(path: str | Path, master: int | None = None) -> Contract:
    prs = Presentation(str(path))
    W, H = prs.slide_width, prs.slide_height
    prs_guides = guides_of(prs.part._element)
    masters = []
    for mi, m in enumerate(prs.slide_masters):
        theme, fonts = read_theme(m)
        pal = offscreen_palette(m, W, theme)
        src = "offscreen"
        if not pal:
            pal = [theme[k] for k in ("dk2", "accent1", "accent2", "accent3", "accent4",
                                      "accent5", "accent6") if k in theme]
            src = "theme"
        mg = guides_of(m._element)
        layouts = [read_layout(l, mi, li, W, H, theme, mg, prs_guides)
                   for li, l in enumerate(m.slide_layouts)]
        masters.append(MasterInfo(mi, theme, fonts, pal, src, layouts))
    if master is None:
        # The master the template's own slides use most is the one it means.
        use = Counter()
        for s in prs.slides:
            for mi, m in enumerate(prs.slide_masters):
                if s.slide_layout in list(m.slide_layouts):
                    use[mi] += 1
        master = use.most_common(1)[0][0] if use else 0
    return Contract(str(path), W, H, master, masters)


# ---------------------------------------------------------------------- CLI
def summary(c: Contract) -> str:
    lines = [f"template  {Path(c.path).name}",
             f"slide     {c.width / EMU_IN:.2f} x {c.height / EMU_IN:.2f} in, "
             f"{len(c.masters)} master(s), default master {c.default_master}"]
    for m in c.masters:
        lines.append(f"master {m.index}: fonts {m.fonts.get('major', '?')} / {m.fonts.get('minor', '?')}; "
                     f"palette ({m.palette_source}) {' '.join(m.palette)}")
        for li in m.layouts:
            src = ",".join(sorted(set(li.content_source.values())))
            trk = ""
            if li.tracker:
                cells = "|".join(("*" + x) if i == li.tracker.highlight else x
                                 for i, x in enumerate(li.tracker.cells))
                trk = f" tracker[{cells}]" + ("" if li.tracker.on_slide else " (off-slide)")
            lines.append(f"  {li.name[:22]:<22} {li.role:<14} {li.content.inches()} ({src})"
                         f" title={li.title or '-'} src={'y' if li.sources_idx is not None else '-'}"
                         f" num={li.number or '-'}{' logo' if li.logo else ''}{trk}")
            for n in li.notes:
                lines.append(f"      note: {n}")
    return "\n".join(lines)


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("template")
    ap.add_argument("--json", help="write the full contract as JSON")
    ap.add_argument("--master", type=int, help="override the default master")
    a = ap.parse_args(argv)
    c = read_contract(a.template, a.master)
    print(summary(c).encode("ascii", "replace").decode("ascii"))
    if a.json:
        Path(a.json).write_text(json.dumps(c.to_dict(), indent=2), encoding="utf-8")
        print(f"wrote {a.json}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
