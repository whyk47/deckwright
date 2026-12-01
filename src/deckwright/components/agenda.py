"""agenda - numbered agenda list.

Form: vertical list of numbered items, current item highlighted.
"""

import math
from deckwright.schema import Obj, Str, List, Num
from deckwright import prims
from deckwright import textfit
from deckwright.contract import Box
from deckwright.style import on
from deckwright.components import _chart

SUMMARY = "Numbered agenda contents."
NEEDS_SOURCE = False

class _FiniteIndex(Num):
    """Do not let YAML .nan/.inf reach Num's integer conversion."""
    def check(self, value, path):
        if isinstance(value, float) and not math.isfinite(value):
            return ["%s: expected a finite index" % path]
        return super().check(value, path)


def _tabs_rule(value, path):
    if value.get("form") != "tabs":
        return []
    items = value.get("items")
    if not isinstance(items, list):
        return ["%s.items: tabs requires a list of plain labels" % path]
    errors = []
    if len(items) > 6:
        errors.append("%s.items: tabs supports 2-6 labels" % path)
    current = value.get("current")
    if (isinstance(current, bool) or not isinstance(current, (int, float))
            or (isinstance(current, float) and not math.isfinite(current))
            or current != int(current) or not 1 <= current <= len(items)):
        errors.append("%s.current: tabs requires an active index from 1 to %d" % (path, len(items)))
    if any(not isinstance(item, str) or not item.strip() for item in items):
        errors.append("%s.items: tab labels must be nonempty text strings" % path)
    if any(isinstance(item, str) and prims.MARKUP.search(item) for item in items):
        errors.append("%s.items: tabs requires plain labels without emphasis markup" % path)
    return errors


SCHEMA = Obj(
    required={"items": List(Str(max_words=12), 2, 12)},
    optional={"current": _FiniteIndex(lo=1, integer=True), "form": Str(choices=["list", "tabs"]),
              "highlight": Str(choices=["current", "all"]),
              "fill": Str(),                  # solid card colour; text turns white
              "fills": List(Str(), 2, 12)},   # one solid colour per item
    rule=_tabs_rule,
)

def render(ctx, box, inputs):
    if inputs.get("form") == "tabs":
        return _tabs(ctx, box, inputs)
    t = ctx.theme
    items = inputs["items"]
    n = len(items)
    
    current = inputs.get("current", 0)
    
    h = box.height / n
    pad_y = int(min(0.08 * h, 914400 * 0.1))
    
    for i, item in enumerate(items):
        is_curr = (i + 1 == current) or inputs.get("highlight") == "all"
        
        r_box = Box(box.left, int(box.top + i * h + pad_y), box.right, int(box.top + (i + 1) * h - pad_y))
        
        # Card background across the row
        fills = inputs.get("fills")
        solid = (fills[i % len(fills)] if fills else inputs.get("fill")) if is_curr else None
        card_fill = solid or (t.light if is_curr else "FFFFFF")
        card_line = solid or (t.accent if is_curr else t.line)
        prims.rect(ctx, r_box, fill=card_fill, line=card_line, lw=1.5 if is_curr else 0.75, radius=int(0.04 * 914400))
        
        badge_d = min(int(r_box.height * 0.65), int(914400 * 0.5))
        cx = r_box.left + prims.PAD * 2 + badge_d // 2
        cy = r_box.top + r_box.height // 2
        
        badge_bg = "FFFFFF" if solid else (t.accent if is_curr else t.light)
        badge_fg = solid or on(badge_bg, t.text)
        prims.badge(ctx, cx, cy, badge_d, str(i + 1), fill=badge_bg, color=badge_fg)
        
        text_box = Box(cx + badge_d // 2 + prims.PAD * 2, r_box.top, r_box.right - prims.PAD * 2, r_box.bottom)
        
        text_color = "FFFFFF" if solid else (t.primary if is_curr else t.text)
        prims.text(ctx, text_box, item, bold=is_curr, size=20 if is_curr else 18, min_pt=12,
                   color=text_color, align="l", anchor="m")
        
    return []


def _tabs(ctx, box, inputs):
    """Compact local channel navigation; caller allocates a shallow strip."""
    items = inputs.get("items") or []
    errors = _tabs_rule(inputs, "agenda")
    if errors or not 2 <= len(items) <= 6:
        ctx.issue("agenda tabs: invalid labels/current; run check before drawing")
        return []
    t = ctx.theme
    gap = int(0.08 * 914400)
    pad = prims.PAD
    width = (box.width - gap * (len(items) - 1)) // len(items)
    inner_h = box.height - pad
    if width <= 2 * pad or inner_h < int(textfit.line_height_pt(t.font_head, 12) * 12700):
        ctx.issue("agenda tabs: region too small for positive tabs and 12pt labels")
        return []
    # Shared size and unbroken labels preserve the navigation strip's hierarchy.
    sizes = [textfit.fit(str(item), width - 2 * pad, inner_h, t.font_head,
                         18, 12, True, max_lines=1) for item in items]
    size = min(f.size for f in sizes)
    dark = _chart.dark_of(t)
    for i, (item, fit) in enumerate(zip(items, sizes)):
        active = i + 1 == inputs["current"]
        x = box.left + i * (width + gap)
        right = box.right if i == len(items) - 1 else x + width
        tab = Box(x, box.top, right, box.bottom)
        shape = prims.rect(ctx, tab, fill=dark if active else t.light,
                           line=None if active else dark, lw=0.75,
                           radius=int(0.06 * 914400))
        shape.name = "Channel tab %d%s" % (i + 1, " active" if active else "")
        text, _ = prims.text(ctx, Box(tab.left + pad, tab.top + pad // 2,
                                    tab.right - pad, tab.bottom - pad // 2),
                            str(item), size=size, bold=active, color="FFFFFF" if active else "000000",
                            head=True, align="c", anchor="m", what="channel tab label")
        if not fit.ok:
            ctx.issue(fit.note("channel tab '%s'" % prims.plain(item)))
    return []
