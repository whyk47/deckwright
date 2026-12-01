"""cause_effect - show that some causes produce an effect, as an equation or a chain.

Form: wide box -> one row. Term, operator, term, ..., operator, result.
Tall box -> the same as a column.
Terms are pale boxes with a primary left bar, result is a dark box.
Operators are narrow slots between them (+ / = or arrows).

Icons: every cause leads with an icon when there is room
(_common.icons_fit: icon >= 0.32in, text at most 2pt smaller than without icons), else
none: above the label in a row, left of it in a column. A term's `icon:` wins; otherwise
the icon is searched from its label. `icons: false` opts out, `icons: true` forces them.
"""

from deckwright.schema import List, Obj, Str
from deckwright.components import _chart
from deckwright.components._common import ICONS_INPUT, Icon, icons_fit, icons_wanted, pointer_icons
from deckwright import prims
from deckwright import textfit
from deckwright.contract import Box
from deckwright.style import tint

SUMMARY = "Cause and effect: 2-4 causes joined by + or arrows into a result, an icon per cause when there is room"
NEEDS_SOURCE = False

TERM = Obj(required={"label": Str(max_words=8)}, optional={"text": Str(max_words=20), "icon": Icon})

SCHEMA = Obj(
    required={
        "terms": List(TERM, 2, 4),
        "result": Obj(required={"label": Str(max_words=10)}, optional={"text": Str(max_words=30)})
    },
    optional={
        "operator": Str(choices=["plus", "arrow"]),
        "heading": Str(max_words=8),
        "icons": ICONS_INPUT,
    }
)

ICON = int(0.55 * 914400)           # the icon side at most


def render(ctx, box, inputs):
    t = ctx.theme
    dark = _chart.dark_of(t)
    terms = inputs["terms"]
    result = inputs["result"]
    op_type = inputs.get("operator", "arrow")

    EMU_IN = 914400
    HEAD_H = int(0.4 * EMU_IN)

    if inputs.get("heading"):
        s = prims.rect(ctx, Box(box.left, box.top, box.right, box.top + HEAD_H), fill=dark)
        prims.label(ctx, s, inputs["heading"], t.sizes["body"], "FFFFFF", bold=True, head=True)
        box = Box(box.left, box.top + HEAD_H + int(0.06 * EMU_IN), box.right, box.bottom)

    is_wide = box.width >= 1.6 * box.height

    term_boxes = []
    op_boxes = []

    ops = (["plus"] * (len(terms) - 1) + ["equal"]) if op_type == "plus" else ["arrow"] * len(terms)

    if is_wide:
        op_w = int(0.45 * EMU_IN)
        avail_w = box.width - len(terms) * op_w
        term_w = int(avail_w / (len(terms) + 1.3))
        res_w = avail_w - len(terms) * term_w

        x = box.left
        for term, op_name in zip(terms, ops):
            term_boxes.append((term, Box(x, box.top, x + term_w, box.bottom)))
            x += term_w
            op_boxes.append((op_name, Box(x, box.top, x + op_w, box.bottom)))
            x += op_w
        res_box = Box(x, box.top, box.right, box.bottom)
    else:
        op_h = int(0.45 * EMU_IN)
        avail_h = box.height - len(terms) * op_h
        term_h = int(avail_h / (len(terms) + 1.3))
        res_h = avail_h - len(terms) * term_h

        y = box.top
        for term, op_name in zip(terms, ops):
            term_boxes.append((term, Box(box.left, y, box.right, y + term_h)))
            y += term_h
            op_boxes.append((op_name, Box(box.left, y, box.right, y + op_h)))
            y += op_h
        res_box = Box(box.left, y, box.right, box.bottom)

    pad = prims.PAD
    gap = int(0.1 * EMU_IN)
    bar_w = int(4 * 12700)

    if is_wide:
        term_inner_w = term_w - 2 * pad - bar_w
        term_inner_h = box.height - 2 * pad
        res_inner_w = res_w - 2 * pad
        res_inner_h = box.height - 2 * pad
    else:
        term_inner_w = box.width - 2 * pad - bar_w
        term_inner_h = term_h - 2 * pad
        res_inner_w = box.width - 2 * pad
        res_inner_h = res_h - 2 * pad

    def solve(tw, th_room):
        """(label pt, text pt, result ok, terms ok) at the largest sizes that fit."""
        l_pt, t_pt = 18, 18
        while True:
            rl_pt = l_pt + 2
            _, rlh = textfit.measure(str(result["label"]), res_inner_w, t.font_head, rl_pt, bold=True)
            rth = 0
            if result.get("text"):
                _, rth = textfit.measure(str(result["text"]), res_inner_w, t.font_body, t_pt)
            # a label split mid-word is no fit while a smaller size is still allowed
            floor = l_pt <= textfit.MIN_PT
            res_ok = rlh + (gap if rth else 0) + rth <= res_inner_h and (
                floor or not textfit.splits(str(result["label"]), res_inner_w, t.font_head, rl_pt, True))
            terms_ok = True
            for term in terms:
                _, lh = textfit.measure(str(term["label"]), tw, t.font_head, l_pt, bold=True)
                th = 0
                if term.get("text"):
                    _, th = textfit.measure(str(term["text"]), tw, t.font_body, t_pt)
                if lh + (gap if th else 0) + th > th_room or (
                        not floor and textfit.splits(str(term["label"]), tw, t.font_head, l_pt, True)):
                    terms_ok = False
                    break
            if res_ok and terms_ok:
                return l_pt, t_pt, res_ok, terms_ok
            if t_pt > textfit.MIN_PT:
                t_pt -= 1
            elif l_pt > textfit.MIN_PT:
                l_pt -= 1
                t_pt = l_pt
            else:
                return l_pt, t_pt, res_ok, terms_ok

    l_pt, t_pt, res_ok, terms_ok = solve(term_inner_w, term_inner_h)
    # an icon leads each cause: above the label in a row (tall boxes), left of it in a column
    side = min(ICON, term_inner_h // 3 if is_wide else term_inner_h, term_inner_w)
    icons = None
    if icons_wanted(inputs):
        iw, ih = (term_inner_w, term_inner_h - side - gap) if is_wide else (term_inner_w - side - 2 * pad,
                                                                            term_inner_h)
        il, it_, ires, iterms = solve(iw, ih)
        has_text = any(term.get("text") for term in terms)
        drop = max(l_pt - il, (t_pt - it_) if has_text else 0)
        base = t_pt if has_text else l_pt
        if icons_fit(ctx, inputs, side, base, base - drop, ires and iterms, "cause_effect"):
            refs = pointer_icons(ctx, inputs, [term["label"] for term in terms], [term.get("icon") for term in terms])
            if refs:
                icons = refs
                l_pt, t_pt, res_ok, terms_ok = il, it_, ires, iterms
                term_inner_w, term_inner_h = iw, ih

    if not res_ok:
        f = textfit.fit(str(result.get("text") or result["label"]), res_inner_w, res_inner_h, t.font_body, 12, 12)
        ctx.issue(f.note("result text") or "result text does not fit at 12pt")
    elif not terms_ok:
        f = textfit.fit(str(terms[0].get("text") or terms[0]["label"]), term_inner_w, term_inner_h, t.font_body, 12, 12)
        ctx.issue(f.note("term text") or "term text does not fit at 12pt")

    for op_name, op_box in op_boxes:
        if op_name in ("plus", "equal"):
            char = "+" if op_name == "plus" else "="
            prims.text(ctx, op_box, char, size=28, bold=True, color=dark, align="c", anchor="m")
        elif op_name == "arrow":
            kind = prims.MSO_SHAPE.CHEVRON if is_wide else prims.MSO_SHAPE.DOWN_ARROW
            op_side = min(op_box.width, op_box.height, int(0.35 * EMU_IN))
            cx, cy = op_box.left + op_box.width // 2, op_box.top + op_box.height // 2
            sh_box = Box(cx - op_side // 2, cy - op_side // 2, cx + op_side // 2, cy + op_side // 2)
            prims.rect(ctx, sh_box, fill=tint(t.primary, 0.6), shape=kind)

    for k, (term, t_box) in enumerate(term_boxes):
        prims.rect(ctx, t_box, fill=t.light)
        bar_box = Box(t_box.left, t_box.top, t_box.left + bar_w, t_box.bottom)
        prims.rect(ctx, bar_box, fill=t.primary)

        _, lh = textfit.measure(str(term["label"]), term_inner_w, t.font_head, l_pt, bold=True)
        th = 0
        if term.get("text"):
            _, th = textfit.measure(str(term["text"]), term_inner_w, t.font_body, t_pt)

        block_h = lh + (gap if th else 0) + th
        inner_left = t_box.left + bar_w + pad
        inner_right = t_box.right - pad
        if icons and is_wide:                   # the icon heads the block, both centred together
            ty = t_box.top + max(pad, (t_box.height - side - gap - block_h) // 2)
            prims.icon(ctx, Box(inner_left, ty, inner_left + side, ty + side), icons[k], dark)
            ty += side + gap
        else:
            ty = t_box.top + max(pad, (t_box.height - block_h) // 2)
        if icons and not is_wide:
            iy = t_box.top + (t_box.height - side) // 2
            prims.icon(ctx, Box(inner_left, iy, inner_left + side, iy + side), icons[k], dark)
            inner_left += side + 2 * pad

        prims.text(ctx, Box(inner_left, ty, inner_right, ty + lh), str(term["label"]),
                   size=l_pt, bold=True, head=True)
        if th:
            ty += lh + gap
            prims.text(ctx, Box(inner_left, ty, inner_right, ty + th), str(term["text"]),
                       size=t_pt, color=t.text)

    prims.rect(ctx, res_box, fill=dark)
    rl_pt = l_pt + 2
    _, rlh = textfit.measure(str(result["label"]), res_inner_w, t.font_head, rl_pt, bold=True)
    rth = 0
    if result.get("text"):
        _, rth = textfit.measure(str(result["text"]), res_inner_w, t.font_body, t_pt)

    block_h = rlh + (gap if rth else 0) + rth
    ty = res_box.top + max(pad, (res_box.height - block_h) // 2)

    inner_left = res_box.left + pad
    inner_right = res_box.right - pad

    prims.text(ctx, Box(inner_left, ty, inner_right, ty + rlh), str(result["label"]),
               size=rl_pt, bold=True, head=True, color="FFFFFF")
    if rth:
        ty += rlh + gap
        prims.text(ctx, Box(inner_left, ty, inner_right, ty + rth), str(result["text"]),
                   size=t_pt, color="FFFFFF")

    return []
