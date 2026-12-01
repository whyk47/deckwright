"""cycle - a flywheel or loop: each stage feeds the next and the last feeds the first.

Form: stages sit as circles on a ring, the first at 12 o'clock and the rest clockwise, joined by
arrowed arcs, with an optional hub in the middle. When the stages carry `text`, the nodes
show their number (or icon) and a legend on the right (under the ring in a column) gives
each stage's bold label and sentence in rows that run the full height. Without text the labels go inside the nodes and
the ring stretches to an ellipse that fills the region. One size for every label.
"""

import math

from deckwright.schema import List, Obj, Str
from deckwright.components._common import Icon, Image
from deckwright.components._photo import photo_circle, all_have_image
from deckwright.components import _chart

from deckwright import prims
from deckwright import textfit
from deckwright.contract import Box
from pptx.enum.shapes import MSO_SHAPE
from deckwright.style import on, tint

SUMMARY = "Cycle / flywheel: 3-6 stages on a loop, optional hub, legend when stages have text"
NEEDS_SOURCE = False

STAGE = Obj(required={"label": Str(max_words=5)}, optional={"text": Str(max_words=20), "icon": Icon, "image": Image})
SCHEMA = Obj(required={"stages": List(STAGE, 3, 6)}, optional={"centre": Str(max_words=6)})

EMU_IN = 914400
TEXT_MAX, HEAD_UP = 18, 2
GAP = int(0.15 * EMU_IN)
MAX_STRETCH = 2.2           # the ring's width may be at most this many times its height
NODE_GAP = int(0.02 * EMU_IN)  # clear space between the boxes of neighbouring nodes


def _ring(area, angles, inside_labels):
    """-> centre (cx, cy), radii (rx, ry) and node radius r. The radii are fitted to where the
    nodes actually fall (three nodes leave the bottom of a circle empty), so the ring's
    nodes touch the area's edges; a ring with a legend stays a circle."""
    n = len(angles)
    side = min(area.width, area.height)
    r = int(side * (0.17 if n <= 4 else 0.14) * (1.2 if inside_labels else 1.0))
    cs, ss = [math.cos(a) for a in angles], [math.sin(a) for a in angles]
    span_x, span_y = max(cs) - min(cs), max(ss) - min(ss)
    while True:
        rx = (area.width - 2 * r) / span_x
        ry = (area.height - 2 * r) / span_y
        if inside_labels:
            rx = min(rx, ry * MAX_STRETCH)
        else:
            rx = ry = min(rx, ry)
        # neighbouring nodes must not share any area: their boxes are apart across or down.
        # A smaller node also widens the ring, so this ends quickly.
        if r <= EMU_IN // 10 or all(
                max(rx * abs(cs[k] - cs[k - 1]), ry * abs(ss[k] - ss[k - 1])) >= 2 * r + NODE_GAP
                for k in range(n)):
            break
        r = int(r * 0.98)
    cx = area.left + r + (area.width - 2 * r - rx * span_x) / 2 - rx * min(cs)
    cy = area.top + r + (area.height - 2 * r - ry * span_y) / 2 - ry * min(ss)
    return int(cx), int(cy), int(rx), int(ry), r


def render(ctx, box, inputs):
    t = ctx.theme
    dark = _chart.dark_of(t)
    pad = prims.PAD
    stages = inputs["stages"]
    n = len(stages)
    colours = t.series(n)
    legend = any(s.get("text") for s in stages)

    if legend and box.width >= box.height:
        side = min(box.height, box.width // 2)
        area = Box(box.left, box.top, box.left + side, box.bottom)
        leg = Box(area.right + GAP, box.top, box.right, box.bottom)
    elif legend:
        # a column: the ring on top, the legend under it
        side = min(box.width, box.height // 2)
        area = Box(box.left, box.top, box.right, box.top + side)
        leg = Box(box.left, area.bottom + GAP, box.right, box.bottom)
    else:
        area, leg = box, None
    angles = [-math.pi / 2 + k * 2 * math.pi / n for k in range(n)]
    cx, cy, rx, ry, r = _ring(area, angles, not legend)
    centres = [(cx + int(rx * math.cos(a)), cy + int(ry * math.sin(a))) for a in angles]

    # arcs first so the nodes sit on top of their ends
    steps = 4
    for k in range(n):
        a1, a2 = angles[k], angles[k] + 2 * math.pi / n
        trim = (r + pad) / float(max(1, min(rx, ry)))
        pts = [(cx + int(rx * math.cos(a)), cy + int(ry * math.sin(a)))
               for a in (a1 + trim + (a2 - a1 - 2 * trim) * j / steps for j in range(steps + 1))]
        for j in range(steps):
            prims.line(ctx, pts[j][0], pts[j][1], pts[j + 1][0], pts[j + 1][1], color=dark, lw=1.5,
                       arrow=(j == steps - 1))

    photo_mode = all_have_image(stages)

    if inputs.get("centre"):
        hub = int(min(rx, ry) - r - 2 * pad)
        if hub > 3 * pad:
            s = prims.rect(ctx, Box(cx - hub, cy - hub, cx + hub, cy + hub), fill=tint(t.primary, 0.85),
                           shape=MSO_SHAPE.OVAL)
            inner = int(hub * 0.7)
            prims.text(ctx, Box(cx - inner, cy - inner, cx + inner, cy + inner), str(inputs["centre"]),
                       max_pt=TEXT_MAX + HEAD_UP, bold=True, head=True, color=dark, align="c", anchor="m",
                       what="cycle hub")
        else:
            ctx.issue("cycle hub left out: the ring is too small for it")

    inner_w = int(r * 1.5)                       # the widest text box that stays inside a circle
    if not legend:
        labels = [str(s["label"]) for s in stages]
        # no word may break mid-word: a long word may use the circle's full
        # width on its centre line, and the shared size steps down until every word fits
        words = [w for lab in labels for w in lab.split()]
        long = max(words, key=lambda w: textfit.width_pt(w, t.font_head, 1, True))

        def word_w(pt):
            return int(textfit.width_pt(long, t.font_head, pt, True) * 12700 / textfit.WIDTH_SAFETY)

        if word_w(textfit.MIN_PT) > inner_w and not photo_mode:
            inner_w = min(int(r * 1.9), word_w(textfit.MIN_PT))
        top = TEXT_MAX
        while top > textfit.MIN_PT and word_w(top) > inner_w:
            top -= 1
        size, fits = textfit.common_size(labels, inner_w, inner_w, t.font_head, top, textfit.MIN_PT, True)
        for f, lab in zip(fits, labels):
            if not f.ok:
                ctx.issue(f.note("cycle stage '%s'" % lab))
    for k, ((x, y), s, fill) in enumerate(zip(centres, stages, colours)):
        if photo_mode:
            photo_circle(ctx, x, y, 2 * r, s["image"], fill)
            if not legend:
                lh = textfit.measure(str(s["label"]), inner_w, t.font_head, size, bold=True)[1]
                prims.text(ctx, Box(x - inner_w // 2, y + r + pad, x + inner_w // 2, y + r + pad + lh),
                           str(s["label"]), size=size, bold=True, head=True, color=dark, align="c", anchor="t")
        else:
            node = prims.rect(ctx, Box(x - r, y - r, x + r, y + r), fill=fill, shape=MSO_SHAPE.OVAL)
            ink = on(fill, t.text)
            if not legend:
                prims.text(ctx, Box(x - inner_w // 2, y - inner_w // 2, x + inner_w // 2, y + inner_w // 2),
                           str(s["label"]), size=size, bold=True, head=True, color=ink, align="c", anchor="m")
            elif s.get("icon"):
                q = int(r * 0.6)
                prims.icon(ctx, Box(x - q, y - q, x + q, y + q), s["icon"], color=ink)
            else:
                prims.label(ctx, node, str(k + 1), max(textfit.MIN_PT, min(28, int(r / 12700 * 0.7))), ink,
                            bold=True, head=True)

    if leg is None:
        return []
    row_h = leg.height // n
    badge = int(0.36 * EMU_IN)
    tw = leg.width - badge - 2 * pad
    room = row_h - 2 * pad
    for size in range(TEXT_MAX, textfit.MIN_PT - 1, -1):
        hs = [(textfit.measure(str(s["label"]), tw, t.font_head, size + HEAD_UP, True)[1],
               textfit.measure(str(s["text"]), tw, t.font_body, size)[1] if s.get("text") else 0) for s in stages]
        if all(a + b <= room for a, b in hs):
            break
    else:
        ctx.issue("cycle legend needs %.2fin a row, the region gives %.2fin at 12pt: cut words"
                  % ((max(a + b for a, b in hs) + 2 * pad) / EMU_IN, row_h / EMU_IN))
    for k, (s, fill, (lh, bh)) in enumerate(zip(stages, colours, hs)):
        y = leg.top + k * row_h
        prims.rect(ctx, Box(leg.left, y + pad // 2, leg.right, y + row_h - pad // 2), fill=t.light)
        ty = y + max(pad, (row_h - lh - bh) // 2)
        if photo_mode:
            x0 = leg.left + pad
        else:
            prims.badge(ctx, leg.left + pad + badge // 2, ty + lh // 2, badge, str(k + 1), fill=fill)
            x0 = leg.left + badge + 2 * pad
        prims.text(ctx, Box(x0, ty, leg.right - pad, ty + lh), str(s["label"]), size=size + HEAD_UP, bold=True,
                   head=True, color=dark)
        if bh:
            prims.text(ctx, Box(x0, ty + lh, leg.right - pad, ty + lh + bh), str(s["text"]), size=size)
    return []
