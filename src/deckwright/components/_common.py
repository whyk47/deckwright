"""Input shapes shared by several components."""

from deckwright import icons
from deckwright.schema import Bool, Num, OneOf, Str  # noqa: F401

Icon = Str()                 # an icon name (see icons.py) or an image path
Image = Str()                # a local image file, relative to the outline
Figure = OneOf(Num(), Str())  # a number, or a formatted figure such as "S$4.2m"
Index = OneOf(Num(lo=1, integer=True), Str())   # 1-based position, or the item's name

def resolve_index(ref, names):
    """A 1-based index or a name -> 0-based index, or None if it matches nothing."""
    if isinstance(ref, bool):
        return None
    if isinstance(ref, int):
        return ref - 1 if 1 <= ref <= len(names) else None
    ref = str(ref).strip().lower()
    for i, n in enumerate(names):
        if str(n).strip().lower() == ref:
            return i
    return None


def index_rule(key, list_key, name_key=None):
    """Cross-field rule: inputs[key] must point at an item of inputs[list_key]."""
    def rule(value, path):
        if value.get(key) is None:
            return []
        items = value.get(list_key) or []
        names = [(it.get(name_key) if name_key and isinstance(it, dict) else it) for it in items]
        if resolve_index(value[key], names) is None:
            return ["%s.%s: %r matches no item of %s (use 1-%d or a name)"
                    % (path, key, value[key], list_key, len(items))]
        return []
    return rule


# ---------------------------------------------------------------- an icon per pointer
# A component with several pointers (cause_effect terms) leads every pointer with an icon,
# all one size, when
#   - the icon side is at least ICON_MIN, and
#   - the text still fits at no less than 2pt under the size it has without icons (>= 12pt).
# Otherwise it draws none (all or none) and says nothing. `icons: false` opts out;
# `icons: true` forces them and raises an issue when there is no room.
# A pointer's `icon:` (file or name) wins; without one the search term comes from its label.

ICON_MIN = int(0.32 * 914400)
ICON_DROP = 2                        # the most the text may shrink to make room, in points
ICONS_INPUT = Bool()                 # the optional `icons:` input every such component takes

def _on_hand(ctx, name):
    """The local file for `name`: the deck's icon folders, then the user's icon folder."""
    from deckwright import prims                                                   # noqa: PLC0415
    return prims.find_icon(ctx, name)


def _derived_icon(ctx, text):
    """The icon a pointer without `icon:` gets: its search term, or failing that one of the
    term's words, when a local file exists for it; else None."""
    term = icons.search_term(text)
    if not term:
        return None
    words = term.split()
    for cand in [term, "-".join(words)] + [v for w in words[::-1] for v in (w, w + "s")]:
        if _on_hand(ctx, cand) is not None:
            return cand
    return None


def icons_wanted(inputs):
    """False only for `icons: false`; check this before measuring the room for icons."""
    return inputs.get("icons") is not False


def pointer_icons(ctx, inputs, labels, explicit):
    """The icon for each pointer, or None for no icons. `labels` are the pointers' label
    texts, `explicit` their `icon:` values (None where absent). With `icons: false` -> None.
    Unforced, a pointer whose icon cannot be sourced means no icons at all (all or none)."""
    mode = inputs.get("icons")
    if mode is False:
        return None
    refs = [e if e else _derived_icon(ctx, lab) for lab, e in zip(labels, explicit)]
    if mode is True:
        return [r or icons.search_term(lab) or "?" for r, lab in zip(refs, labels)]
    return refs if refs and all(refs) else None


def icons_fit(ctx, inputs, side, base_pt, icon_pt, fits, what):
    """The space test. `base_pt`: the text size without icons; `icon_pt`, `fits`: the size
    and whether everything fits with icons. Forced icons with no room raise an issue."""
    from deckwright import textfit                                                 # noqa: PLC0415
    ok = side >= ICON_MIN and fits and icon_pt >= max(textfit.MIN_PT, base_pt - ICON_DROP)
    if not ok and inputs.get("icons") is True:
        ctx.issue("%s: icons forced (icons: true) but there is no room (icon %.2fin, min %.2fin; "
                  "text %gpt with icons vs %gpt without): drop `icons: true` or cut words"
                  % (what, side / 914400.0, ICON_MIN / 914400.0, icon_pt, base_pt))
        return True
    return ok
