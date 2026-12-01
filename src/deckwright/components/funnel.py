"""funnel - a filter funnel narrowing stage by stage, with the drop-off called out.

Form: one centred bar per stage, its width growing with
the stage's value from a floor (so the smallest still holds its number), the value in
white inside the bar, the stage label (and an optional detail) in a column on the left,
and the stage-to-stage conversion in a column on the right. The drop-off stage's bar and
its conversion turn the accent colour; an optional dashed callout box under the funnel
says what the drop costs.
"""

from deckwright.schema import Bool, List, Num, Obj, Str
from deckwright.components._common import Index, index_rule, resolve_index
from deckwright.components import _chart

from deckwright import prims
from deckwright import textfit
from deckwright.contract import Box
from deckwright.style import mix, on

SUMMARY = "Filter funnel: 3-7 narrowing stages with values, biggest drop-off called out"
NEEDS_SOURCE = True

STAGE = Obj(required={"label": Str(max_words=6), "value": Num(lo=0)},
            optional={"detail": Str(max_words=12)})


def _rule(value, path):
    errs = index_rule("drop_off_at", "stages", "label")(value, path)
    vals = [s["value"] for s in value.get("stages") or []]
    for i in range(1, len(vals)):
        if vals[i] > vals[i - 1]:
            errs.append("%s.stages[%d].value: %r is larger than the stage before (%r); a funnel narrows"
                        % (path, i, vals[i], vals[i - 1]))
    d = value.get("drop_off_at")
    if d is not None and not errs:
        k = resolve_index(d, [s["label"] for s in value["stages"]])
        if k == 0:
            errs.append("%s.drop_off_at: the first stage has nothing before it to drop from" % path)
    return errs


SCHEMA = Obj(
    required={"stages": List(STAGE, 3, 7)},
    optional={"drop_off_at": Index, "callout": Str(max_words=20), "unit": Str(),
              "shape": Str(choices=["bars", "funnel"]),
              "rates": Bool()},     # false hides conversion rates (stages from different surveys)
    rule=_rule,
)

EMU_IN = 914400
TEXT_MAX = 18
BAR_F = 0.72                       # bar height as a share of its row
MIN_W_F = 0.18                     # every bar starts from this share of the widest


def _band(ctx, pts, fill):
    """One closed polygon (a trapezoid, or a rectangle for the spout) as a freeform shape."""
    b = ctx.slide.shapes.build_freeform(*pts[0])
    b.add_line_segments(pts[1:], close=True)
    shp = b.convert_to_shape()
    shp.fill.solid()
    shp.fill.fore_color.rgb = prims.rgb(fill)
    shp.line.color.rgb = prims.rgb("FFFFFF")
    shp.line.width = prims.Pt(1.5)
    shp.shadow.inherit = False
    return shp


def _render_funnel(ctx, box, inputs):
    """shape: funnel - stacked trapezoids joined edge to edge; value and (rate) inside each band."""
    t = ctx.theme
    stages = inputs["stages"]
    n = len(stages)
    dark = _chart.dark_of(t)
    unit = inputs.get("unit")
    d = resolve_index(inputs["drop_off_at"], [s["label"] for s in stages]) \
        if inputs.get("drop_off_at") is not None else None
    size = TEXT_MAX
    widest = max(textfit.width_pt(str(s["label"]), t.font_body, size, True) for s in stages)
    lab_w = int(min(box.width * 0.4, max(box.width * 0.18, widest * 12700 / textfit.WIDTH_SAFETY
                                          + 2 * prims.PAD)))
    area = Box(box.left + lab_w + prims.PAD, box.top, box.right, box.bottom)
    call_h = 0
    callout = inputs.get("callout")
    if callout:
        cf = textfit.fit(str(callout), box.width - 4 * prims.PAD, int(0.9 * EMU_IN), t.font_body, size,
                         textfit.MIN_PT, True)
        if not cf.ok:
            ctx.issue(cf.note("callout"))
        call_h = cf.height_emu + 5 * prims.PAD
    row_h = (box.height - (call_h + ctx.grid // 2 if call_h else 0)) // n
    lsizes = []
    for s in stages:
        room = row_h - (_chart.label_h(ctx) if s.get("detail") else 0)
        f = textfit.fit(str(s["label"]), lab_w - prims.PAD, room, t.font_body, size, textfit.MIN_PT, True,
                        max_lines=1)    # drawn in a one-line box below
        lsizes.append(f.size)
        if not f.ok:
            ctx.issue(f.note("stage label '%s'" % s["label"]))
    lsize = min(lsizes)
    vmax = float(max(s["value"] for s in stages)) or 1.0
    vals = [_chart.with_unit(_chart.fmt(s["value"]), unit) for s in stages]
    rates = [""] + ["(%d%%)" % round(100.0 * s["value"] / p["value"]) if p["value"] else "(-)"
                    for p, s in zip(stages, stages[1:])]
    if inputs.get("rates") is False:
        rates = [""] * n
    cx = (area.left + area.right) // 2
    # edge widths: top of stage i from its value; the last stage is a straight spout
    edge = [int(area.width * (MIN_W_F + (1 - MIN_W_F) * s["value"] / vmax)) for s in stages]
    edge.append(edge[-1])
    vsize = min(24, max(textfit.MIN_PT, int(row_h * 0.34 / 12700)))
    for i, s in enumerate(stages):
        y = box.top + i * row_h
        hot = i == d
        fill = t.accent if hot else mix(dark, "FFFFFF", 0.4 * i / max(1, n - 1))
        wt, wb = edge[i], edge[i + 1]
        _band(ctx, [(cx - wt // 2, y), (cx + wt // 2, y), (cx + wb // 2, y + row_h),
                    (cx - wb // 2, y + row_h)], fill).name = "Funnel stage %d" % (i + 1)
        # text sits in the band's narrower (bottom) half-width
        tw = int((wt + wb) / 2 - 2 * prims.PAD)
        two = bool(rates[i])
        vh = _chart.label_h(ctx, vsize)
        rh = _chart.label_h(ctx)
        block = vh + (rh if two else 0)
        ty = y + (row_h - block) // 2
        col = on(fill, t.text)
        fsz = textfit.fit(vals[i], tw, vh, t.font_head, vsize, textfit.MIN_PT, True, max_lines=1)
        if not fsz.ok:
            ctx.issue(fsz.note("funnel value '%s'" % vals[i]))
        prims.text(ctx, Box(cx - tw // 2, ty, cx + tw // 2, ty + vh), vals[i], size=fsz.size, bold=True,
                   head=True, color=col, align="c", anchor="m")
        if two:
            prims.text(ctx, Box(cx - tw // 2, ty + vh, cx + tw // 2, ty + block), rates[i],
                       size=textfit.MIN_PT, bold=hot, color=col, align="c", anchor="m")
        lh = _chart.label_h(ctx, lsize)
        lblock = lh + (_chart.label_h(ctx) if s.get("detail") else 0)
        ly = y + (row_h - lblock) // 2
        prims.text(ctx, Box(box.left, ly, box.left + lab_w, ly + lh), str(s["label"]), size=lsize, bold=True,
                   align="r", color=t.accent if hot else t.text)
        if s.get("detail"):
            prims.text(ctx, Box(box.left, ly + lh, box.left + lab_w, ly + lblock), str(s["detail"]),
                       size=textfit.MIN_PT, align="r", color=t.text, italic=True)
    if callout:
        cy = box.top + n * row_h + ctx.grid // 2
        shp = prims.rect(ctx, Box(box.left, cy, box.right, cy + call_h), line=t.accent if d is not None else dark,
                         lw=1.25)
        shp.line.dash_style = prims.MSO_LINE_DASH_STYLE.DASH
        prims.label(ctx, shp, str(callout), cf.size, t.text, bold=True, margins=2 * prims.PAD)
    return []


def render(ctx, box, inputs):
    if inputs.get("shape") == "funnel":
        return _render_funnel(ctx, box, inputs)
    t = ctx.theme
    stages = inputs["stages"]
    n = len(stages)
    dark = _chart.dark_of(t)
    unit = inputs.get("unit")
    d = resolve_index(inputs["drop_off_at"], [s["label"] for s in stages]) \
        if inputs.get("drop_off_at") is not None else None
    size = TEXT_MAX

    # ---- columns: labels | bars | conversion
    widest = max(textfit.width_pt(str(s["label"]), t.font_body, size, True) for s in stages)
    lab_w = int(min(box.width * 0.4, max(box.width * 0.18, widest * 12700 / textfit.WIDTH_SAFETY
                                          + 2 * prims.PAD)))
    rates = [""] + ["%d%% convert" % round(100.0 * s["value"] / p["value"]) if p["value"] else "-"
                    for p, s in zip(stages, stages[1:])]
    if inputs.get("rates") is False:
        rates = [""] * n
    csize = t.sizes["body"]
    conv_w = int(max(textfit.width_pt(r, t.font_body, csize, True) for r in rates) * 12700
                 / textfit.WIDTH_SAFETY) + prims.PAD
    bars = Box(box.left + lab_w + prims.PAD, box.top, box.right - conv_w - prims.PAD, box.bottom)

    # ---- rows and callout
    call_h = 0
    callout = inputs.get("callout")
    if callout:
        cf = textfit.fit(str(callout), box.width - 4 * prims.PAD, int(0.9 * EMU_IN), t.font_body, size,
                         textfit.MIN_PT, True)
        if not cf.ok:
            ctx.issue(cf.note("callout"))
        call_h = cf.height_emu + 5 * prims.PAD
    row_h = (box.height - (call_h + ctx.grid // 2 if call_h else 0)) // n    # rows share the region
    top = box.top
    lsizes = []
    for s in stages:
        room = row_h - (_chart.label_h(ctx) if s.get("detail") else 0)
        f = textfit.fit(str(s["label"]), lab_w - prims.PAD, room, t.font_body, size, textfit.MIN_PT, True,
                        max_lines=1)    # drawn in a one-line box below
        lsizes.append(f.size)
        if not f.ok:
            ctx.issue(f.note("stage label '%s'" % s["label"]))
    lsize = min(lsizes)
    vmax = float(max(s["value"] for s in stages)) or 1.0
    vals = [_chart.with_unit(_chart.fmt(s["value"]), unit) for s in stages]
    vsize = min(28, max(textfit.MIN_PT, int(row_h * BAR_F / 12700 / 1.8)))

    for i, s in enumerate(stages):
        y = top + i * row_h
        hot = i == d
        fill = t.accent if hot else mix(dark, "FFFFFF", 0.4 * i / max(1, n - 1))
        # floor plus a proportional share: small stages stay readable, yet 60 is still
        # visibly wider than 30 (a plain floor would draw them the same width)
        w = int(bars.width * (MIN_W_F + (1 - MIN_W_F) * s["value"] / vmax))
        cx = (bars.left + bars.right) // 2
        bh = int(row_h * BAR_F)
        bar = Box(cx - w // 2, y + (row_h - bh) // 2, cx - w // 2 + w, y + (row_h - bh) // 2 + bh)
        shp = prims.rect(ctx, bar, fill=fill)
        isize = vsize                       # shrink toward 12pt to stay inside before going outside
        while isize > textfit.MIN_PT and textfit.width_pt(vals[i], t.font_head, isize, True) * 12700 \
                >= w - 2 * prims.PAD:
            isize -= 1
        fits_inside = textfit.width_pt(vals[i], t.font_head, isize, True) * 12700 < w - 2 * prims.PAD
        if fits_inside:
            prims.label(ctx, shp, vals[i], isize, on(fill, t.text), bold=True, head=True)
        else:
            out = Box(bar.right + prims.PAD // 2, bar.top, bars.right, bar.bottom)
            osize = textfit.fit(vals[i], out.width, out.height, t.font_head, vsize, textfit.MIN_PT, True,
                                max_lines=1).size
            prims.text(ctx, out, vals[i],
                       size=osize, bold=True, head=True, color=t.accent if hot else dark, anchor="m")
        lh = _chart.label_h(ctx, lsize)
        block = lh + (_chart.label_h(ctx) if s.get("detail") else 0)
        ty = y + (row_h - block) // 2
        prims.text(ctx, Box(box.left, ty, box.left + lab_w, ty + lh), str(s["label"]), size=lsize, bold=True,
                   align="r", color=t.accent if hot else t.text)
        if s.get("detail"):
            prims.text(ctx, Box(box.left, ty + lh, box.left + lab_w, ty + block), str(s["detail"]),
                       size=textfit.MIN_PT, align="r", color=t.text, italic=True)
        if i and rates[i]:
            prims.text(ctx, Box(box.right - conv_w, y - _chart.label_h(ctx, csize) // 2, box.right,
                                y + _chart.label_h(ctx, csize) // 2), rates[i], size=csize,
                       bold=hot, color=t.accent if hot else t.text, align="l", anchor="m")
    if callout:
        cy = top + n * row_h + ctx.grid // 2
        cb = Box(box.left, cy, box.right, cy + call_h)
        shp = prims.rect(ctx, cb, line=t.accent if d is not None else dark, lw=1.25)
        shp.line.dash_style = prims.MSO_LINE_DASH_STYLE.DASH
        prims.label(ctx, shp, str(callout), cf.size, t.text, bold=True, margins=2 * prims.PAD)
    return []
