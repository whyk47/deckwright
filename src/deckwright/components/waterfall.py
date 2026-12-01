"""waterfall - revenue / cost bridge from a start value to an end value.

Form: the start bar in the theme's dark colour from zero, each step floating from the
running total (increases in a tint of the theme's dark colour, decreases in the accent), dashed
connectors carrying the level from bar to bar, optional subtotal bars, and the end bar
(computed, never typed, so the bridge always adds up). Values sit above increases and
anchors and below decreases; step labels wrap under the axis at 12pt.
"""

from deckwright.schema import List, Num, Obj, Str
from deckwright.components import _chart

from deckwright import prims
from deckwright import textfit
from deckwright.contract import Box
from deckwright.style import tint

SUMMARY = "Waterfall: start bar, signed revenue/cost steps, optional subtotals, end bar"
NEEDS_SOURCE = True

STEP = Obj(required={"label": Str(max_words=5), "value": Num()})
ANCHOR = Obj(required={"label": Str(max_words=5), "value": Num()})
SUBTOTAL = Obj(required={"after": Num(lo=1, integer=True), "label": Str(max_words=5)})


def _build(inputs):
    """Build-up mode: no start (or mode: build) - the bars stack from zero to a total."""
    return inputs.get("mode") == "build" or not inputs.get("start")


def _rule(value, path):
    n = len(value.get("steps") or [])
    errs = ["%s.subtotals[%d].after: step %d does not exist (1-%d)" % (path, i, s["after"], n)
            for i, s in enumerate(value.get("subtotals") or []) if s["after"] > n]
    if _build(value):
        errs += ["%s.steps[%d].value: %g is negative; a build-up chart only adds (use a start for a bridge)"
                 % (path, i, s["value"]) for i, s in enumerate(value.get("steps") or []) if s["value"] < 0]
    if value.get("end_value") is not None and not errs:
        total = (value["start"]["value"] if value.get("start") else 0.0)             + sum(s["value"] for s in value.get("steps") or [])
        if abs(total - value["end_value"]) > 1e-6 * max(1.0, abs(total)):
            errs.append("%s.end_value: %g, but start plus steps is %g; fix a step"
                        % (path, value["end_value"], total))
    return errs


SCHEMA = Obj(
    required={"steps": List(STEP, 1, 12), "end_label": Str(max_words=5)},
    optional={"start": ANCHOR, "mode": Str(choices=["bridge", "build"]),
              "subtotals": List(SUBTOTAL), "unit": Str(), "end_value": Num(),
              "heading": Str(max_words=8)},
    rule=_rule,
)

EMU_IN = 914400


def bars(inputs):
    """[(label, bottom, top, kind, value)] with kind start | up | down | subtotal | end."""
    out = []
    build = _build(inputs)
    run = inputs["start"]["value"] if inputs.get("start") else 0.0
    if inputs.get("start"):
        out.append((inputs["start"]["label"], 0.0, run, "up" if build else "start", run))
    subs = {s["after"]: s["label"] for s in inputs.get("subtotals") or []}
    for k, s in enumerate(inputs["steps"], 1):
        v = s["value"]
        out.append((s["label"], run, run + v, "up" if v >= 0 else "down", v))
        run += v
        if k in subs:
            out.append((subs[k], 0.0, run, "subtotal", run))
    out.append((inputs["end_label"], 0.0, run, "end", run))
    return out


def _label_fmt(inputs):
    """Value-label formatter: build-up charts of small decimals keep one decimal (407.7, 2,060.9)."""
    vals = [s["value"] for s in inputs["steps"]]
    if inputs.get("start"):
        vals.append(inputs["start"]["value"])
    if _build(inputs) and any(abs(v - round(v)) > 1e-9 for v in vals):
        return lambda v, signed=False: ("{:,.1f}".format(v))
    return _chart.fmt


def render(ctx, box, inputs):
    t = ctx.theme
    fmt = _label_fmt(inputs)
    build = _build(inputs)
    size = textfit.MIN_PT
    lh = _chart.label_h(ctx)
    dark = _chart.dark_of(t)
    # increases in a mid tint of the theme's dark colour on every template (a red primary
    # would read as a loss), decreases in the accent, anchors solid, subtotals between
    fills = {"start": dark, "end": dark, "subtotal": tint(dark, 0.25), "up": tint(dark, 0.55),
             "down": t.accent}
    bs = bars(inputs)
    top = box.top
    if inputs.get("heading") or inputs.get("unit"):
        title = inputs.get("heading", "")
        if inputs.get("unit"):
            title = ("%s (%s)" % (title, inputs["unit"])) if title else inputs["unit"]
        prims.text(ctx, Box(box.left, top, box.right, top + int(0.36 * EMU_IN)), title,
                   size=t.sizes["body"], bold=True, head=True, anchor="m")
        prims.line(ctx, box.left, top + int(0.36 * EMU_IN), box.right, top + int(0.36 * EMU_IN),
                   color=dark, lw=1.25)
        top += int(0.36 * EMU_IN)

    n = len(bs)
    col = box.width / float(n)
    label_w = int(col) - int(0.04 * EMU_IN)
    lines = max(len(textfit.wrap(str(b[0]), label_w, t.font_body, size, b[3] in ("start", "end")))
                for b in bs)
    if lines > 3:
        ctx.issue("a waterfall label needs %d lines at 12pt: shorten the labels or widen the region" % lines)
    lo = min(0.0, min(min(b[1], b[2]) for b in bs))
    hi = max(max(b[1], b[2]) for b in bs)
    plot = Box(box.left, top + lh + int(0.08 * EMU_IN), box.right,
               box.bottom - lines * lh - int(0.08 * EMU_IN))
    if plot.height < int(1.0 * EMU_IN):
        ctx.issue("waterfall has %.2fin for its bars: give it more height" % (plot.height / EMU_IN))
    span = (hi - lo) or 1.0
    scale = (plot.height - lh) / span                     # room for a label under the lowest bar
    y = lambda v: int(plot.bottom - lh * (lo < 0) - (v - lo) * scale)
    bar_w = int(min(col * 0.66, 1.0 * EMU_IN))
    prev_level, prev_right = None, None
    for i, (label, a, b, kind, v) in enumerate(bs):
        cx = int(box.left + col * (i + 0.5))
        ya, yb = y(a), y(b)
        r = Box(cx - bar_w // 2, min(ya, yb), cx + bar_w // 2, max(max(ya, yb), min(ya, yb) + 9525))
        prims.rect(ctx, r, fill=fills[kind])
        if prev_level is not None:
            prims.line(ctx, prev_right, y(prev_level), r.left, y(prev_level), color=t.muted, lw=0.75, dash=True)
        prev_level, prev_right = b, r.right
        text = fmt(v, signed=kind in ("up", "down") and not build)
        if kind == "down":
            vb = Box(int(box.left + col * i), r.bottom + int(0.02 * EMU_IN), int(box.left + col * (i + 1)),
                     r.bottom + int(0.02 * EMU_IN) + lh)
        else:
            vb = Box(int(box.left + col * i), r.top - lh - int(0.02 * EMU_IN), int(box.left + col * (i + 1)),
                     r.top - int(0.02 * EMU_IN))
        prims.text(ctx, vb, text, size=size, bold=kind in ("start", "end", "subtotal"), align="c")
        prims.text(ctx, Box(int(box.left + col * i) + int(0.02 * EMU_IN), plot.bottom + int(0.08 * EMU_IN),
                            int(box.left + col * (i + 1)) - int(0.02 * EMU_IN),
                            plot.bottom + int(0.08 * EMU_IN) + lines * lh),
                   str(label), size=size, align="c", bold=kind in ("start", "end"))
    prims.line(ctx, box.left, y(0), box.right, y(0), color=t.text, lw=1.0)
    return []
