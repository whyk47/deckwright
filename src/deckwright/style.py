"""
style.py - the template's palette and fonts turned into drawing roles and a type scale.

The off-screen palette order is the designer's intent, so roles follow it:
the first chromatic colour is `primary`, the next `secondary`; `accent`
(highlights: the winning option, the bottleneck) is the legible swatch furthest in hue
from primary. Pale low-chroma swatches become
`light` (card fills); near-black neutrals become `text`. Anything a template does
not supply is derived by tinting `primary`. A deck may override any role through
the outline's `deck: roles:` setting.
"""

from dataclasses import dataclass, field

from pptx.dml.color import RGBColor

# type scale, in points. Body never goes below 12.
SIZES = {"hero": 28, "kpi": 24, "head": 16, "body": 14, "small": 12}
# accent1 of the stock Office themes (2007, 2013, 2023): such a theme carries no brand colour
OFFICE_ACCENT1 = {"4F81BD", "4472C4", "156082", "5B9BD5"}


def rgb(hexc):
    return RGBColor.from_string(hexc.upper())


def _ch(hexc):
    return [int(hexc[i:i + 2], 16) for i in (0, 2, 4)]


def lum(hexc):
    r, g, b = _ch(hexc)
    return (0.2126 * r + 0.7152 * g + 0.0722 * b) / 255.0


def chroma(hexc):
    c = _ch(hexc)
    return (max(c) - min(c)) / 255.0


def hue(hexc):
    r, g, b = (x / 255.0 for x in _ch(hexc))
    mx, mn = max(r, g, b), min(r, g, b)
    d = mx - mn
    if d == 0:
        return -1.0
    if mx == r:
        h = ((g - b) / d) % 6
    elif mx == g:
        h = (b - r) / d + 2
    else:
        h = (r - g) / d + 4
    return h * 60


def _hue_gap(a, b):
    if a < 0 or b < 0:
        return 0.0
    d = abs(a - b) % 360
    return min(d, 360 - d)


def mix(a, b, f):
    f = max(0.0, min(1.0, f))
    return "".join("%02X" % int(round(x + (y - x) * f)) for x, y in zip(_ch(a), _ch(b)))


def tint(hexc, f):
    return mix(hexc, "FFFFFF", f)


def shade(hexc, f):
    return mix(hexc, "000000", f)


def striking(hexc):
    """A loud, saturated colour (for example a pure red): right for a thin bar or one marker,
    tiring as a large fill."""
    return chroma(hexc) >= 0.6 and lum(hexc) > 0.16


def deep(hexc):
    """The calm tone of a colour for large fills: a striking colour shaded to about the
    lightness of a deep wine red; any other colour unchanged."""
    return shade(hexc, 1 - 0.14 / lum(hexc)) if striking(hexc) else hexc


def on(fill_hex, dark="000000"):
    """Text colour that reads on `fill_hex`."""
    return "FFFFFF" if lum(fill_hex) < 0.55 else dark


@dataclass
class Theme:
    primary: str
    secondary: str
    accent: str
    light: str
    text: str
    muted: str
    line: str
    font_head: str
    font_body: str
    sizes: dict = field(default_factory=lambda: dict(SIZES))
    swatches: list = field(default_factory=list)      # the palette in order, for series colours

    @property
    def deep(self):
        """Primary for large fills: calmed when the primary is striking (visual hierarchy)."""
        return deep(self.primary)

    def series(self, n):
        """n distinct fills for chart series / segments, palette order first."""
        base = [self.primary, self.secondary, self.accent]
        base += [c for c in self.swatches if chroma(c) > 0.12 and lum(c) < 0.85 and c not in base]
        out = list(base[:n])
        k = 1
        while len(out) < n:
            out.append(tint(base[(len(out)) % len(base)], 0.35 * k))
            k = k + 1 if len(out) % len(base) == 0 else k
        return out


def from_master(master, overrides=None):
    """contract.MasterInfo -> Theme."""
    pal = [c.upper() for c in (master.palette or [])]
    theme = master.theme or {}
    chromatic = [c for c in pal if chroma(c) > 0.12 and lum(c) < 0.85]
    lights = [c for c in pal if lum(c) > 0.85 and chroma(c) < 0.2 and c != "FFFFFF"]
    darks = [c for c in pal if lum(c) < 0.2 and chroma(c) < 0.12]

    primary = chromatic[0] if chromatic else (theme.get("accent1") or "1F4E79")
    secondary = chromatic[1] if len(chromatic) > 1 else tint(primary, 0.35)
    # the highlight must contrast with the brand colour and still carry white or dark text:
    # furthest in hue from primary among saturated, mid-luminance swatches (bright cyan is out)
    def legible(cs):
        return [c for c in cs if c not in (primary, secondary) and chroma(c) > 0.3 and 0.1 < lum(c) < 0.65]

    def gap(c):
        return _hue_gap(hue(c), hue(primary))

    cands = legible(pal)
    stock = (theme.get("accent1") or "").upper() in OFFICE_ACCENT1   # an unbranded Office theme
    if (not cands or max(map(gap, cands)) < 60) and not stock:     # monochrome palette: widen
        cands += legible([theme.get("accent%d" % i, "").upper() for i in range(1, 7)
                          if theme.get("accent%d" % i)])
    accent = max(cands, key=gap) if cands else (theme.get("accent2") or shade(primary, 0.3))
    light = lights[0] if lights else tint(primary, 0.9)
    # text is black, white or a palette colour, never grey
    text = darks[0] if darks else "000000"
    fonts = master.fonts or {}
    t = Theme(primary=primary, secondary=secondary, accent=accent, light=light, text=text,
              muted=mix(text, "FFFFFF", 0.45), line=mix(text, "FFFFFF", 0.75),   # strokes only, never text
              font_head=fonts.get("major") or "Arial", font_body=fonts.get("minor") or "Arial",
              swatches=pal)
    for k, v in (overrides or {}).items():
        if hasattr(t, k) and isinstance(v, str):
            setattr(t, k, v.upper().lstrip("#"))
    return t


def uniform_fade(dark, cap=0.45, ink="000000"):
    """The largest fade (<= cap) toward white that keeps a chevron row's text one colour: every
    stage header reads in the same ink."""
    f = cap
    while f > 0 and on(mix(dark, "FFFFFF", f), ink) != on(dark, ink):
        f = round(f - 0.05, 2)
    return max(0.0, f)
