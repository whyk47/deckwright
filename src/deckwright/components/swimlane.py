"""swimlane - Actor lanes (rows) x steps (columns); boxes placed by lane and step, linked in list order.

Form: Grid with lane labels on left, step headers on top. Boxes are pills in lane-step cells. Each box links
to the next one listed, so hand-offs between lanes show (elbow arrows); `break: true` starts a new chain.
"""

from deckwright.schema import Obj, Str, List, Bool
from deckwright import prims
from deckwright.contract import Box
from deckwright.style import on

SUMMARY = "Actor lanes (rows) x steps (columns); boxes placed by lane and step, linked in list order."
NEEDS_SOURCE = False


def check_boxes(val, path=""):
    if not isinstance(val, dict):
        return []
    lanes = val.get("lanes", [])
    steps = val.get("steps", [])
    boxes = val.get("boxes", [])
    issues = []
    prefix = f"{path}: " if path else ""
    for i, b in enumerate(boxes):
        if isinstance(b, dict):
            lane = b.get("lane")
            step = b.get("step")
            if lane and lane not in lanes:
                issues.append(f"{prefix}boxes[{i}].lane '{lane}' not in lanes")
            if step and step not in steps:
                issues.append(f"{prefix}boxes[{i}].step '{step}' not in steps")
    return issues


SCHEMA = Obj(
    required={
        "lanes": List(Str(max_words=4), 2, 6),
        "steps": List(Str(max_words=6), 2, 8),
        "boxes": List(
            Obj(
                required={
                    "lane": Str(),
                    "step": Str(),
                    "label": Str(max_words=10)
                },
                optional={"break": Bool()}
            ),
            1,
            24
        )
    },
    rule=check_boxes
)


def render(ctx, box, inputs):
    lanes = inputs["lanes"]
    steps = inputs["steps"]
    boxes = inputs["boxes"]
    t = ctx.theme

    n_lanes = len(lanes)
    n_steps = len(steps)

    lane_label_w = min(int(1.6 * 914400), int(box.width * 0.22))
    step_label_h = min(int(0.55 * 914400), int(box.height * 0.14))

    grid_w = box.width - lane_label_w
    grid_h = box.height - step_label_h

    col_w = grid_w / float(n_steps)
    row_h = grid_h / float(n_lanes)

    # Step headers across top
    for j, step in enumerate(steps):
        cx = box.left + lane_label_w + j * col_w
        b = Box(int(cx + prims.PAD), box.top, int(cx + col_w - prims.PAD), box.top + step_label_h)
        prims.text(ctx, b, step, size=14, min_pt=12, bold=True, color=t.primary, align="c", anchor="m")
        prims.line(ctx, int(cx), int(box.top), int(cx), int(box.bottom), color=t.line, lw=0.75)

    prims.line(ctx, int(box.left + lane_label_w + n_steps * col_w), int(box.top),
               int(box.left + lane_label_w + n_steps * col_w), int(box.bottom), color=t.line, lw=0.75)

    # Lane rows and labels
    for i, lane in enumerate(lanes):
        cy = box.top + step_label_h + i * row_h
        # Alternating lane shading
        if i % 2 == 1:
            prims.rect(ctx, Box(box.left, int(cy), box.right, int(cy + row_h)), fill=t.light)
        b = Box(box.left + prims.PAD, int(cy), int(box.left + lane_label_w - prims.PAD * 1.5), int(cy + row_h))
        prims.text(ctx, b, lane, size=14, min_pt=12, bold=True, color=t.text, align="r", anchor="m")
        prims.line(ctx, int(box.left), int(cy), int(box.right), int(cy), color=t.line, lw=0.75)

    prims.line(ctx, int(box.left), int(box.top + step_label_h + n_lanes * row_h),
               int(box.right), int(box.top + step_label_h + n_lanes * row_h), color=t.line, lw=0.75)

    # Top border and strong vertical divider between actors and process
    prims.line(ctx, int(box.left), int(box.top), int(box.right), int(box.top), color=t.line, lw=0.75)
    prims.line(ctx, int(box.left + lane_label_w), int(box.top),
               int(box.left + lane_label_w), int(box.bottom), color=t.primary, lw=1.5)

    # Boxes, in list order: the flow runs from each box to the next (break: true starts a new chain)
    p_w = int(col_w * 0.84)
    p_h = int(min(row_h * 0.55, 0.7 * 914400))
    placed = []
    for b in boxes:
        if b["lane"] not in lanes or b["step"] not in steps:
            continue
        i, j = lanes.index(b["lane"]), steps.index(b["step"])
        cx = box.left + lane_label_w + j * col_w
        cy = box.top + step_label_h + i * row_h
        p_b = Box(int(cx + (col_w - p_w) / 2), int(cy + (row_h - p_h) / 2),
                  int(cx + (col_w + p_w) / 2), int(cy + (row_h + p_h) / 2))
        placed.append((i, j, p_b, b))

    for (i0, j0, a, _), (i1, j1, z, b) in zip(placed, placed[1:]):
        if b.get("break"):
            continue
        _link(ctx, a, z, i0, j0, i1, j1, t.accent)

    pill_color = on(t.primary, t.text)
    for _, _, p_b, b in placed:
        prims.pill(ctx, p_b, b["label"], fill=t.primary, color=pill_color, bold=True)

    return []


def _link(ctx, a, z, i0, j0, i1, j1, color):
    """Arrow a -> z: straight in a lane, vertical within a step, else an elbow through the column gap."""
    ay, zy = (a.top + a.bottom) // 2, (z.top + z.bottom) // 2
    ax, zx = (a.left + a.right) // 2, (z.left + z.right) // 2
    if i0 == i1:
        x0, x1 = (a.right, z.left) if j1 > j0 else (a.left, z.right)
        prims.line(ctx, int(x0), int(ay), int(x1), int(zy), color=color, lw=1.5, arrow=True)
    elif j0 == j1:
        y0, y1 = (a.bottom, z.top) if i1 > i0 else (a.top, z.bottom)
        prims.line(ctx, int(ax), int(y0), int(zx), int(y1), color=color, lw=1.5, arrow=True)
    else:
        mx = (a.right + z.left) // 2 if j1 > j0 else (a.left + z.right) // 2
        x0 = a.right if j1 > j0 else a.left
        x1 = z.left if j1 > j0 else z.right
        prims.line(ctx, int(x0), int(ay), int(mx), int(ay), color=color, lw=1.5)
        prims.line(ctx, int(mx), int(ay), int(mx), int(zy), color=color, lw=1.5)
        prims.line(ctx, int(mx), int(zy), int(x1), int(zy), color=color, lw=1.5, arrow=True)
