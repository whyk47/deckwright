"""
regions.py - split a slide's content box into the regions its layout names.

All arithmetic is in EMU on contract.Box. The gutter between regions is one grid
(0.25in) by default, the same unit the template guides are drawn on, and every
region stays inside the box it was cut from.
"""


from deckwright.contract import Box   # noqa: E402

EMU_PER_IN = 914400
GRID = EMU_PER_IN // 4                 # 0.25in
TOP_ROW_MAX = int(1.25 * EMU_PER_IN)   # a KPI row never takes more than this
TOP_ROW_SHARE = 0.24
BANNER_H = int(0.7 * EMU_PER_IN)       # the "+ banner" strip: two lines of 16pt with padding
BANNER_SLIM_H = int(0.42 * EMU_PER_IN) # banner: slim, for dense evidence slides: one line of 13-14pt
BANNER_DROP = int(0.08 * EMU_PER_IN)   # the strip sits just above the
                                       # sources line, not on the content box's bottom edge


def inset(box, dx, dy=None):
    dy = dx if dy is None else dy
    return Box(box.left + dx, box.top + dy, box.right - dx, box.bottom - dy)


def hsplit(box, weights, gap=GRID):
    """Side by side, widths in proportion to `weights`."""
    n = len(weights)
    free = box.width - gap * (n - 1)
    total = float(sum(weights))
    out, x = [], box.left
    for i, w in enumerate(weights):
        right = box.right if i == n - 1 else x + int(round(free * w / total))
        out.append(Box(x, box.top, right, box.bottom))
        x = right + gap
    return out


def vsplit(box, weights, gap=GRID):
    """Stacked top to bottom, heights in proportion to `weights`."""
    n = len(weights)
    free = box.height - gap * (n - 1)
    total = float(sum(weights))
    out, y = [], box.top
    for i, w in enumerate(weights):
        bottom = box.bottom if i == n - 1 else y + int(round(free * w / total))
        out.append(Box(box.left, y, box.right, bottom))
        y = bottom + gap
    return out


def take_top(box, height, gap=GRID):
    """-> (top strip of `height`, the rest below it)."""
    height = min(height, box.height - gap)
    return (Box(box.left, box.top, box.right, box.top + height),
            Box(box.left, box.top + height + gap, box.right, box.bottom))


def take_bottom(box, height, gap=GRID):
    """-> (the rest above, bottom strip of `height`)."""
    height = min(height, box.height - gap)
    return (Box(box.left, box.top, box.right, box.bottom - height - gap),
            Box(box.left, box.bottom - height, box.right, box.bottom))


def take_left(box, width, gap=GRID):
    width = min(width, box.width - gap)
    return (Box(box.left, box.top, box.left + width, box.bottom),
            Box(box.left + width + gap, box.top, box.right, box.bottom))


def grid(box, rows, cols, gap=GRID):
    """Row-major list of rows*cols equal cells."""
    return [cell for row in vsplit(box, [1] * rows, gap) for cell in hsplit(row, [1] * cols, gap)]


def areas(box, rows, cols, named, gap=GRID):
    """Free segmentation: row and column tracks by weight, each name spanning its cells
    (row0, col0, row1, col1 inclusive). A span absorbs the gutters it crosses."""
    ys = vsplit(box, list(rows), gap)
    xs = hsplit(box, list(cols), gap)
    return {name: Box(xs[c0].left, ys[r0].top, xs[c1].right, ys[r1].bottom)
            for name, (r0, c0, r1, c1) in named.items()}


def split(box, layout, gap=GRID):
    """spec.Layout -> {region name: Box}."""
    if getattr(layout, "banner", False):
        import dataclasses
        body, strip = take_bottom(box, BANNER_SLIM_H if layout.banner == "slim" else BANNER_H, gap)
        strip = Box(strip.left, strip.top + BANNER_DROP, strip.right, strip.bottom + BANNER_DROP)
        inner = dataclasses.replace(layout, regions=[r for r in layout.regions if r != "banner"],
                                    banner=False)
        out = split(body, inner, gap)
        out["banner"] = strip
        return out
    k = layout.kind
    if k == "full" or k == "invalid":
        return {"body": box}
    if k == "areas":
        return areas(box, layout.rows, layout.cols, layout.areas, gap)
    if k == "left-right":
        left, right = hsplit(box, list(layout.ratio or (50, 50)), gap)
        return {"left": left, "right": right}
    if k == "top-body":
        top, body = take_top(box, min(TOP_ROW_MAX, int(box.height * TOP_ROW_SHARE)), gap)
        return {"top": top, "body": body}
    if k == "grid":
        return dict(zip(layout.regions, grid(box, 2, 2, gap)))
    if k == "columns":
        return dict(zip(layout.regions, hsplit(box, [1] * len(layout.regions), gap)))
    if k == "rows":
        return dict(zip(layout.regions, vsplit(box, [1] * len(layout.regions), gap)))
    raise ValueError("no region split for layout kind %r" % k)


def contains(outer, inner, tol=0):
    return (inner.left >= outer.left - tol and inner.top >= outer.top - tol
            and inner.right <= outer.right + tol and inner.bottom <= outer.bottom + tol)
