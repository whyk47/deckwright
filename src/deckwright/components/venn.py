"""venn - 2 or 3 overlapping circles with labels and an optional centre label.

Form: Overlapping circles side-by-side or in a triangle. Uses series colors with pale tints.
Labels are placed in non-overlapping text boxes to ensure zero overlap errors.
"""

from deckwright.schema import Obj, Str, List
from deckwright import prims
from deckwright.contract import Box
from deckwright.style import tint
from pptx.enum.shapes import MSO_SHAPE

SUMMARY = "2 or 3 overlapping circles with labels and an optional centre label."
NEEDS_SOURCE = False

SCHEMA = Obj(
    required={
        "circles": List(Obj(required={"label": Str(max_words=6)}), 2, 3)
    },
    optional={
        "centre": Str(max_words=6)
    }
)

EMU_IN = 914400


def render(ctx, box, inputs):
    circles = inputs["circles"]
    centre = inputs.get("centre")
    t = ctx.theme

    # Outer container card to guarantee region fill
    prims.rect(ctx, box, fill="FFFFFF", line=t.line, radius=int(0.04 * EMU_IN))

    n = len(circles)
    series_colors = t.series(n)

    if n == 2:
        d = int(min(box.height * 0.78, box.width * 0.46))
        cy = int(box.top + box.height / 2)
        cx1 = int(box.left + box.width / 2 - d * 0.32)
        cx2 = int(box.left + box.width / 2 + d * 0.32)

        # Draw circle shapes (fill + border, no text inside shape)
        c1_box = Box(cx1 - d // 2, cy - d // 2, cx1 + d // 2, cy + d // 2)
        c2_box = Box(cx2 - d // 2, cy - d // 2, cx2 + d // 2, cy + d // 2)

        prims.rect(ctx, c1_box, fill=tint(series_colors[0], 0.82), line=series_colors[0], lw=1.5, shape=MSO_SHAPE.OVAL)
        prims.rect(ctx, c2_box, fill=tint(series_colors[1], 0.82), line=series_colors[1], lw=1.5, shape=MSO_SHAPE.OVAL)

        # Non-overlapping text boxes for circle 1 and circle 2 labels
        lbl1_box = Box(cx1 - d // 2 + prims.PAD * 2, cy - int(d * 0.18), cx1 - int(d * 0.08), cy + int(d * 0.18))
        lbl2_box = Box(cx2 + int(d * 0.08), cy - int(d * 0.18), cx2 + d // 2 - prims.PAD * 2, cy + int(d * 0.18))

        prims.text(ctx, lbl1_box, circles[0]["label"], size=16, min_pt=12, bold=True, color=series_colors[0], align="c", anchor="m")
        prims.text(ctx, lbl2_box, circles[1]["label"], size=16, min_pt=12, bold=True, color=series_colors[1], align="c", anchor="m")

        if centre:
            cx_mid = (cx1 + cx2) // 2
            mid_w = int(d * 0.34)
            mid_box = Box(cx_mid - mid_w // 2, cy - int(d * 0.18), cx_mid + mid_w // 2, cy + int(d * 0.18))
            prims.text(ctx, mid_box, centre, size=15, min_pt=12, bold=True, color=t.text, align="c", anchor="m")

    else:
        # the triangle spans 1.64d wide and 1.56d tall; leave a margin inside the card
        d = int(min(box.height * 0.60, box.width * 0.56))
        cx_mid = int(box.left + box.width / 2)
        cy_mid = int(box.top + box.height / 2)

        cx1 = cx_mid
        cy1 = int(cy_mid - d * 0.28)

        cx2 = int(cx_mid - d * 0.32)
        cy2 = int(cy_mid + d * 0.28)

        cx3 = int(cx_mid + d * 0.32)
        cy3 = int(cy_mid + d * 0.28)

        # Draw 3 circle shapes
        for (cx, cy, col) in [(cx1, cy1, series_colors[0]), (cx2, cy2, series_colors[1]), (cx3, cy3, series_colors[2])]:
            c_box = Box(cx - d // 2, cy - d // 2, cx + d // 2, cy + d // 2)
            prims.rect(ctx, c_box, fill=tint(col, 0.82), line=col, lw=1.5, shape=MSO_SHAPE.OVAL)

        # Non-overlapping text boxes
        lbl1_box = Box(cx1 - int(d * 0.36), cy1 - int(d * 0.44), cx1 + int(d * 0.36), cy1 - int(d * 0.14))
        # outer lobes: below the top circle, the free chord is about 0.64d wide (outer edge to
        # the neighbouring circle), centred 0.16d outward of the circle's own centre
        lw_, lt, lb = int(d * 0.56), cy2 + int(d * 0.02), cy2 + int(d * 0.30)
        lbl2_box = Box(cx2 - int(d * 0.16) - lw_ // 2, lt, cx2 - int(d * 0.16) + lw_ // 2, lb)
        lbl3_box = Box(cx3 + int(d * 0.16) - lw_ // 2, lt, cx3 + int(d * 0.16) + lw_ // 2, lb)

        for b, c, col in [(lbl1_box, circles[0], series_colors[0]), (lbl2_box, circles[1], series_colors[1]),
                          (lbl3_box, circles[2], series_colors[2])]:
            prims.text(ctx, b, c["label"], max_pt=15, min_pt=12, bold=True, color=col, align="c",
                       anchor="m", what="venn label '%s'" % c["label"])

        if centre:
            # a dark pill over the triple overlap, sized to its text: the overlap alone is too
            # small to hold a word at 12pt
            from deckwright.textfit import width_pt
            mid_h = int(0.30 * EMU_IN)
            mid_w = int(width_pt(centre, t.font_body, 13, bold=True) / 72 * EMU_IN) + mid_h + prims.PAD
            centre_cy = int((cy1 + cy2 + cy3) / 3)
            mid_box = Box(cx_mid - mid_w // 2, centre_cy - mid_h // 2, cx_mid + mid_w // 2, centre_cy + mid_h // 2)
            prims.pill(ctx, mid_box, centre, fill=t.text, max_pt=13)

    return []
