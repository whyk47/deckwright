"""quote - a stakeholder's own words as evidence, with who said it.

Form: an optional dark heading strip, then a pale
panel with a large theme-colour opening quote mark, the quote in italic filling the panel
(24pt down to 12pt), and the attribution under it in bold ("- Name, role or occasion").
An optional photo of the speaker takes the right third of the panel.
"""

from deckwright.schema import Obj, Str
from deckwright.components._common import Image
from deckwright.components import _chart

from deckwright import prims
from deckwright import textfit
from deckwright.contract import Box

SUMMARY = "Quote: a stakeholder's words with attribution, optional heading and speaker photo"
NEEDS_SOURCE = True

SCHEMA = Obj(required={"quote": Str(max_words=45), "who": Str(max_words=8)},
             optional={"role": Str(max_words=12), "heading": Str(max_words=6), "image": Image})

EMU_IN = 914400
HEAD_H = int(0.42 * EMU_IN)
GAP = int(0.1 * EMU_IN)
MARK_PT = 44
TEXT_MAX = 24                       # a quote is display text: 2pt over the 20pt banner
OPEN_QUOTE = "\u201c"


def render(ctx, box, inputs):
    t = ctx.theme
    dark = _chart.dark_of(t)
    pad = prims.PAD
    mark = int(textfit.line_height_pt(t.font_head, MARK_PT, True) * 12700)
    top = box.top
    if inputs.get("heading"):
        s = prims.rect(ctx, Box(box.left, top, box.right, top + HEAD_H), fill=dark)
        prims.label(ctx, s, str(inputs["heading"]), t.sizes["body"], "FFFFFF", bold=True, head=True)
        top += HEAD_H + GAP

    panel = Box(box.left, top, box.right, box.bottom)
    prims.rect(ctx, panel, fill=t.light)
    right = panel.right
    if inputs.get("image"):
        img_w = panel.width // 3
        prims.image(ctx, Box(panel.right - img_w, panel.top, panel.right, panel.bottom), inputs["image"],
                    focus="auto")
        right = panel.right - img_w

    who = str(inputs["who"]) + (", " + str(inputs["role"]) if inputs.get("role") else "")
    attrib = "\u2013 " + who
    tw = right - panel.left - mark - 3 * pad
    _, ah = textfit.measure(attrib, tw, t.font_body, textfit.MIN_PT + 2, True)
    attrib_box = Box(panel.left + mark + pad, panel.bottom - pad - ah, right - 2 * pad, panel.bottom - pad)

    prims.text(ctx, Box(panel.left + pad, panel.top + pad, panel.left + mark + pad, panel.top + pad + mark),
               OPEN_QUOTE, size=MARK_PT, bold=True, color=t.primary, head=True)
    qbox = Box(panel.left + mark + pad, panel.top + 2 * pad, right - 2 * pad, attrib_box.top - pad)
    prims.text(ctx, qbox, str(inputs["quote"]), max_pt=TEXT_MAX, italic=True, anchor="m", what="quote")
    prims.text(ctx, attrib_box, attrib, size=textfit.MIN_PT + 2, bold=True, color=dark, align="r")
    return []
