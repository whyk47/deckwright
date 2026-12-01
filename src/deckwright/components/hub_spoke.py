"""hub_spoke - one central actor connected to 3-8 surrounding actors.

Form: a central circle (the hub) connected to an ellipse of 3-8 spoke cards. The cards
are sized and placed so the entire arrangement perfectly fills its layout region, with
no empty bands at the edges even for odd numbers of spokes. Connectors from the hub
support arrows and inline flow labels.
"""

import math

from deckwright.schema import Bool, List, Obj, Str, OneOf
from deckwright.components._common import Image
from deckwright.components._photo import photo_circle, all_have_image
from deckwright.components import _chart

from deckwright import prims
from deckwright import textfit
from deckwright.contract import Box
from deckwright.style import tint

SUMMARY = "Hub and spoke: a central actor linked to 3-8 surrounding actors"
NEEDS_SOURCE = False

DRIVER = Obj(required={"label": Str(max_words=6)},
             optional={"text": Str(max_words=18),
                       "icon": Str(),
                       "image": Image,
                       "emphasis": Bool(),
                       "flow": Str(max_words=5)})

SCHEMA = Obj(required={"hub": OneOf(Str(max_words=6), Obj(required={"label": Str(max_words=6)}, optional={"image": Image})), "spokes": List(DRIVER, 3, 8)},
             optional={"arrows": Str(choices=["none", "out", "in", "both"])})

EMU_IN = 914400


def render(ctx, box, inputs):
    t = ctx.theme
    spokes = inputs["spokes"]
    n = len(spokes)
    
    # 12 o'clock is -pi/2, layout clockwise
    c_xs = [math.cos(-math.pi / 2 + i * 2 * math.pi / n) for i in range(n)]
    c_ys = [math.sin(-math.pi / 2 + i * 2 * math.pi / n) for i in range(n)]
    span_x = max(c_xs) - min(c_xs) if max(c_xs) > min(c_xs) else 2.0
    span_y = max(c_ys) - min(c_ys) if max(c_ys) > min(c_ys) else 2.0

    icon_side = int(0.35 * EMU_IN)
    hub_d = int(0.28 * min(box.width, box.height))
    hub_r = hub_d // 2
    clear = int(0.05 * EMU_IN)
    base_w = int(box.width * (0.24 if n <= 6 else 0.20))

    # Parse hub
    hub_val = inputs["hub"]
    if isinstance(hub_val, dict):
        hub_label = str(hub_val["label"])
        hub_image = hub_val.get("image")
    else:
        hub_label = str(hub_val)
        hub_image = None
        
    photo_mode = hub_image is not None and all_have_image(spokes)

    def word_w(text, family, size, bold=False):
        words = prims.plain(str(text)).split() or [""]
        return max(int(textfit.width_pt(w, family, size, bold) * 12700 / textfit.WIDTH_SAFETY) for w in words)

    def sizing(s):
        """-> (card_w, card_h, fits) at body size `s` (labels at s + 2)."""
        card_w = base_w
        for sp in spokes:
            extra = 2 * prims.PAD + (icon_side + prims.PAD if sp.get("icon") else 0) + 4 * 12700
            need = word_w(sp["label"], t.font_head, s + 2, True)
            if sp.get("text"):
                need = max(need, word_w(sp["text"], t.font_body, s))
            card_w = max(card_w, need + extra)
        max_h = 0
        for sp in spokes:
            inner_w = card_w - 2 * prims.PAD - (icon_side + prims.PAD if sp.get("icon") else 0)
            lh = textfit.measure(str(sp["label"]), inner_w, t.font_head, s + 2, bold=True)[1]
            if photo_mode:
                req_h = hub_d + 2 * (prims.PAD + lh)
                card_w = max(card_w, hub_d)
            else:
                th = textfit.measure(str(sp["text"]), inner_w, t.font_body, s)[1] if sp.get("text") else 0
                req_h = 4 * 12700 + prims.PAD + lh + (prims.PAD // 2 + th if th else 0) + prims.PAD
                if sp.get("icon"):
                    req_h = max(req_h, 4 * 12700 + 2 * prims.PAD + icon_side)
            max_h = max(max_h, req_h)
        ry = (box.height - max_h) / span_y
        rx = (box.width - card_w) / span_x
        # no word is broken, no card touches the hub's square, no two cards touch
        pos = [(rx * c_xs[i], ry * c_ys[i]) for i in range(n)]
        hits = any(abs(x) < card_w / 2 + hub_r + clear and abs(y) < max_h / 2 + hub_r + clear for x, y in pos)
        hits = hits or any(abs(pos[i][0] - pos[j][0]) < card_w + clear and abs(pos[i][1] - pos[j][1]) < max_h + clear
                           for i in range(n) for j in range(i + 1, n))
        ok = max_h <= box.height * 0.45 and card_w <= box.width * 0.45 and not hits
        return card_w, max_h, ok

    best_s = textfit.MIN_PT
    for s in range(18, textfit.MIN_PT - 1, -1):
        card_w, card_h, ok = sizing(s)
        if ok:
            best_s = s
            break
    else:
        card_w, card_h, _ = sizing(textfit.MIN_PT)
        card_w = min(card_w, int(box.width * 0.45))
        card_h = min(card_h, int(box.height * 0.45))
    # Scale and shift the ellipse so the cards exactly touch the layout region's edges
    ry = (box.height - card_h) / span_y
    rx = (box.width - card_w) / span_x
    cx = box.left + card_w / 2 - min(c_xs) * rx
    cy = box.top + card_h / 2 - min(c_ys) * ry

    colors = t.series(n)
    arrows = inputs.get("arrows", "none")
    line_clr = _chart.dark_of(t)

    # Hub
    if photo_mode:
        photo_circle(ctx, int(cx), int(cy), hub_d, hub_image, line_clr)
    else:
        hub_box = Box(int(cx - hub_r), int(cy - hub_r), int(cx + hub_r), int(cy + hub_r))
        hub_shape = prims.rect(ctx, hub_box, fill=line_clr, shape=prims.MSO_SHAPE.OVAL)
        hub_inner = int(hub_d * 0.7)
        hf = textfit.fit(prims.plain(hub_label), hub_inner, hub_inner, t.font_head, t.sizes["head"], textfit.MIN_PT, True)
        if not hf.ok:
            ctx.issue(hf.note("hub text"))
        prims.label(ctx, hub_shape, hub_label, hf.size, "FFFFFF", bold=True, head=True)

    label_s = best_s + 2
    text_s = best_s
    
    for i, sp in enumerate(spokes):
        card_cx = cx + rx * c_xs[i]
        card_cy = cy + ry * c_ys[i]
        card_box = Box(round(card_cx - card_w / 2), round(card_cy - card_h / 2), round(card_cx + card_w / 2), round(card_cy + card_h / 2))
        
        # Connector
        dx, dy = card_cx - cx, card_cy - cy
        dist = math.hypot(dx, dy)
        if dist > 0:
            hx = cx + hub_r * dx / dist
            hy = cy + hub_r * dy / dist
            
            hw, hh = card_w / 2, card_h / 2
            vx, vy = cx - card_cx, cy - card_cy
            scale_x = hw / abs(vx) if abs(vx) > 1e-9 else float('inf')
            scale_y = hh / abs(vy) if abs(vy) > 1e-9 else float('inf')
            scale = min(scale_x, scale_y)
            ex = card_cx + scale * vx
            ey = card_cy + scale * vy
            
            hx, hy, ex, ey = int(hx), int(hy), int(ex), int(ey)
            mx, my = (hx + ex) // 2, (hy + ey) // 2
            
            if arrows == "both":
                prims.line(ctx, mx, my, hx, hy, color=line_clr, lw=1.25, arrow=True)
                prims.line(ctx, mx, my, ex, ey, color=line_clr, lw=1.25, arrow=True)
            elif arrows == "out":
                prims.line(ctx, hx, hy, ex, ey, color=line_clr, lw=1.25, arrow=True)
            elif arrows == "in":
                prims.line(ctx, ex, ey, hx, hy, color=line_clr, lw=1.25, arrow=True)
            else:
                prims.line(ctx, hx, hy, ex, ey, color=line_clr, lw=1.25, arrow=False)
                
            flow = sp.get("flow")
            if flow:
                flow_str = str(flow)
                fw_pt = textfit.width_pt(flow_str, t.font_body, textfit.MIN_PT)
                fw = int(fw_pt * 12700 / textfit.WIDTH_SAFETY) + 2 * prims.PAD
                fh = int(textfit.line_height_pt(t.font_body, textfit.MIN_PT) * 12700) + prims.PAD
                flow_box = Box(int(mx - fw / 2), int(my - fh / 2), int(mx + fw / 2), int(my + fh / 2))
                prims.rect(ctx, flow_box, fill="FFFFFF")
                prims.text(ctx, flow_box, flow_str, size=textfit.MIN_PT, align="c", anchor="m")

        # Card
        emph = bool(sp.get("emphasis"))
        fill_clr = tint(t.accent, 0.9) if emph else t.light
        bar_clr = t.accent if emph else colors[i]
        
        if photo_mode:
            photo_circle(ctx, int(card_cx), int(card_cy), hub_d, sp["image"], bar_clr)
            lh = textfit.measure(str(sp["label"]), card_w, t.font_head, label_s, bold=True)[1]
            prims.text(ctx, Box(int(card_cx - card_w / 2), int(card_cy + hub_d / 2 + prims.PAD), int(card_cx + card_w / 2), int(card_cy + hub_d / 2 + prims.PAD + lh)), str(sp["label"]), size=label_s, bold=True, head=True, color=line_clr, align="c", anchor="t")
        else:
            prims.rect(ctx, card_box, fill=fill_clr, radius=int(0.05 * EMU_IN))
            top_bar = Box(card_box.left, card_box.top, card_box.right, card_box.top + 4 * 12700)
            prims.rect(ctx, top_bar, fill=bar_clr)
            
            icon_x = card_box.left + prims.PAD
            text_x = icon_x + icon_side + prims.PAD if sp.get("icon") else icon_x
            inner_w = card_box.right - prims.PAD - text_x
            
            _, lh = textfit.measure(str(sp["label"]), inner_w, t.font_head, label_s, bold=True)
            th = textfit.measure(str(sp["text"]), inner_w, t.font_body, text_s)[1] if sp.get("text") else 0
            
            block_h = lh + (prims.PAD // 2 + th if th else 0)
            content_h = max(icon_side if sp.get("icon") else 0, block_h)
            cy_start = card_box.top + 4 * 12700 + prims.PAD + max(0, (card_h - 4 * 12700 - 2 * prims.PAD - content_h) // 2)
            
            if sp.get("icon"):
                prims.icon(ctx, Box(icon_x, cy_start, icon_x + icon_side, cy_start + icon_side), sp["icon"], color=bar_clr)
                
            text_y = cy_start + max(0, (content_h - block_h) // 2)
            
            lf = textfit.fit(prims.plain(str(sp["label"])), inner_w, lh, t.font_head, label_s, label_s, bold=True)
            if not lf.ok:
                ctx.issue(lf.note(f"spoke label '{sp['label']}'"))
            prims.text(ctx, Box(text_x, text_y, text_x + inner_w, text_y + lh), str(sp["label"]), size=label_s, bold=True, head=True, color=t.text)
            
            if sp.get("text"):
                tf = textfit.fit(prims.plain(str(sp["text"])), inner_w, th, t.font_body, text_s, text_s)
                if not tf.ok:
                    ctx.issue(tf.note(f"spoke text '{sp['text'][:10]}...'"))
                prims.text(ctx, Box(text_x, text_y + lh + prims.PAD // 2, text_x + inner_w, text_y + lh + prims.PAD // 2 + th), str(sp["text"]), size=text_s, color=t.text)
                
            req_h = 4 * 12700 + 2 * prims.PAD + content_h
            if req_h > card_h:
                ctx.issue(f"spoke '{sp['label']}' overflows its card at {best_s}pt")

    return []
