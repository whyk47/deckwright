"""_photo.py - circular photo nodes, shared by cycle and hub_spoke."""

from pptx.enum.shapes import MSO_SHAPE

from deckwright import prims
from deckwright.contract import Box

EMU_IN = 914400
RING_W = 3 * 12700           # ring on a circular photo


# ---------------------------------------------------------------- circular photo node
def photo_circle(ctx, cx, cy, d, image_spec, ring_colour=None):
    """Draw a circular photo centred on (cx, cy) with diameter `d` and a coloured ring.
    `image_spec` is a local file path.
    Returns True if the photo was drawn, False if it fell back to a placeholder."""
    box = Box(cx - d // 2, cy - d // 2, cx + d // 2, cy + d // 2)
    ring = ring_colour or ctx.theme.primary
    # draw the ring as a filled circle behind the photo
    prims.rect(ctx, box, fill=ring, shape=MSO_SHAPE.OVAL)
    inset = max(int(d * 0.06), RING_W)
    inner = Box(box.left + inset, box.top + inset, box.right - inset, box.bottom - inset)
    try:
        pic = prims.image(ctx, inner, image_spec, mode="cover", focus=(0.5, 0.3))
        if hasattr(pic, "auto_shape_type"):
            pic.auto_shape_type = MSO_SHAPE.OVAL
        return True
    except Exception:  # noqa: BLE001
        # placeholder: a white disc (the ring shows behind it)
        prims.rect(ctx, inner, fill="FFFFFF", shape=MSO_SHAPE.OVAL)
        ctx.issue("photo node: image not drawn; placeholder used")
        return False


def all_have_image(items, key="image"):
    """True when EVERY item has a truthy `key`: photos are drawn for all nodes or none."""
    return all(it.get(key) for it in items)
