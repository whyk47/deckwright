"""Drawn-chart helpers: number labels and the theme's dark colour.

Charts are drawn from shapes, not embedded chart objects, so every label is sized by
textfit (12pt floor), coloured from the theme and checked by verify like any other shape.
Editing a chart means editing the outline and rebuilding, which keeps numbers and
narrative in one place.
"""

import re

from deckwright import textfit
from deckwright.style import lum

EMU_IN = 914400


def fmt(v, unit="", signed=False):
    """1234.5 -> '1,235'; 12.34 -> '12.3'; 0.5 -> '0.5'; with a sign on request."""
    a = abs(v)
    if a >= 100:
        s = "{:,.0f}".format(a)
    elif a >= 10 or a == int(a):
        s = ("{:,.0f}" if a == int(a) else "{:,.1f}").format(a)
    else:
        s = "{:.1f}".format(a)
    sign = "-" if v < 0 else ("+" if signed and v > 0 else "")
    return sign + s + (unit if unit and not unit[0].isalpha() else "")


CURRENCY = re.compile(r"(S\$|US\$|A\$|HK\$|RM|\$|€|£|¥)\s*(k|m|mn|bn|b)?", re.I)


def with_unit(number, unit):
    """'3.2' + 'S$m' -> 'S$3.2m'; '38' + '%' -> '38%'; '6' + 'FTE' -> '6 FTE'."""
    if not unit:
        return number
    m = CURRENCY.fullmatch(unit.strip())
    if m:
        return "%s%s%s" % (m.group(1), number, m.group(2) or "")
    if unit.strip() in ("%", "x", "pp"):
        return number + unit.strip()
    return "%s %s" % (number, unit)


def dark_of(t):
    return min((t.primary, t.secondary), key=lum)


def label_h(ctx, size=textfit.MIN_PT, lines=1):
    return int(textfit.line_height_pt(ctx.theme.font_body, size) * 12700 * lines)
