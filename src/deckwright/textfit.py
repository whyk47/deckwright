"""
textfit.py - real font metrics for wrapping and fitting text before it is drawn.

PowerPoint gives no layout feedback to python-pptx, so a component that guesses
"about 60 characters a line" overflows its box on one template and floats in
white space on the next. This module measures with the template's own font
files (PIL), wraps greedily the way PowerPoint does, and either returns the
largest size that fits or says how many words must go.

On Windows, font files are found in the font registry (machine and user) and in
Office's cloud-font cache (Aptos lives there). On Linux and macOS the standard font
folders are scanned. A family that is not installed falls back to a similar one, and
the result says so. Text measured with a stand-in is less exact than text measured
with the real font.
"""

import os
import re
from dataclasses import dataclass, field
from functools import lru_cache
from pathlib import Path

from PIL import ImageFont

EMU_PER_PT = 12700
SCALE = 20                    # measure at 20 px per pt for sub-point precision
WIDTH_SAFETY = 0.99           # width margin, calibrated against PowerPoint's own line wrapping
LINE_HEIGHT = 1.2             # PowerPoint single spacing = 1.2 x size for every font measured;
                              # font ascent+descent was off by up to 20% (Calibri)
MIN_PT = 12                   # floor for body text

WIN_FONTS = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
USER_FONTS = Path(os.environ.get("LOCALAPPDATA", "")) / "Microsoft" / "Windows" / "Fonts"
CLOUD_FONTS = Path(os.environ.get("LOCALAPPDATA", "")) / "Microsoft" / "FontCache" / "4" / "CloudFonts"

# Metric stand-ins for families that are not installed (closest advance widths).
FALLBACK = {
    "montserrat": "Verdana", "poppins": "Verdana", "open sans": "Segoe UI",
    "aptos": "Segoe UI", "aptos display": "Segoe UI", "inter": "Segoe UI",
    "roboto": "Arial", "lato": "Calibri", "helvetica": "Arial", "helvetica neue": "Arial",
}
DEFAULT_FALLBACK = "Arial"
# tried after Arial; Liberation Sans shares Arial's advance widths
LAST_RESORT = ("Liberation Sans", "DejaVu Sans")
UNIX_FONT_DIRS = (Path("/usr/share/fonts"), Path("/usr/local/share/fonts"), Path.home() / ".fonts",
                  Path.home() / ".local" / "share" / "fonts", Path("/Library/Fonts"),
                  Path("/System/Library/Fonts"), Path.home() / "Library" / "Fonts")


BIG_PT = None                                   # deck: big_pt fixes {{big number}} size


def big_size(size_pt):
    """Size of a {{big number}} run: deck big_pt when set, else body + 8pt capped at 32pt."""
    return BIG_PT if BIG_PT else min(32, size_pt + 8)


def cite_size(size_pt):
    """Size of a ^^citation^^ run: about two thirds of the body size, never under 7pt."""
    return max(7, round(size_pt * 0.65))


def _scan_dirs(dirs):
    """{(family_lower, bold, italic): path} read from the font files under `dirs`."""
    out = {}
    styles = {"Regular": (False, False), "Book": (False, False), "Bold": (True, False),
              "Italic": (False, True), "Oblique": (False, True), "Bold Italic": (True, True),
              "Bold Oblique": (True, True)}
    for d in dirs:
        if not d.is_dir():
            continue
        for p in sorted(d.rglob("*")):
            if p.suffix.lower() not in (".ttf", ".otf"):
                continue
            try:
                family, style = ImageFont.truetype(str(p), 10).getname()
            except OSError:
                continue
            if family and style in styles:
                out.setdefault((family.lower(),) + styles[style], str(p))
    return out


@lru_cache(maxsize=1)
def _registry():
    """{(family_lower, bold, italic): path} of installed fonts: the Windows font registry,
    or the standard font folders elsewhere."""
    out = {}
    try:
        import winreg
    except ImportError:
        return _scan_dirs(UNIX_FONT_DIRS)
    keys = ((winreg.HKEY_LOCAL_MACHINE, WIN_FONTS), (winreg.HKEY_CURRENT_USER, USER_FONTS))
    for hive, base in keys:
        try:
            k = winreg.OpenKey(hive, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts")
        except OSError:
            continue
        i = 0
        while True:
            try:
                name, value, _ = winreg.EnumValue(k, i)
            except OSError:
                break
            i += 1
            m = re.match(r"^(.*?)\s*\((TrueType|OpenType)\)$", name)
            if not m or "&" in name:
                continue
            label = m.group(1)
            styles = re.findall(r"\b(Bold|Italic|Light|Semibold|SemiBold|Black|Medium|Thin)\b", label)
            family = re.sub(r"\s*\b(Bold|Italic|Light|Semibold|SemiBold|Black|Medium|Thin|Regular)\b", "",
                            label).strip().lower()
            if set(styles) - {"Bold", "Italic"}:
                continue
            path = Path(value) if os.path.isabs(value) else base / value
            out.setdefault((family, "Bold" in styles, "Italic" in styles), str(path))
    return out


@lru_cache(maxsize=None)
def _cloud(family):
    """{(bold, italic): newest file} for a family in Office's cloud-font cache."""
    d = CLOUD_FONTS / family
    found = {}
    if not d.is_dir() and len(family.split()) > 1:
        # a weight named as a family ("Montserrat ExtraBold") lives in the base family's folder
        d = CLOUD_FONTS / family.rsplit(" ", 1)[0]
    if not d.is_dir():
        return found
    for p in sorted(d.glob("*.[ot]tf"), key=lambda p: p.stat().st_mtime, reverse=True):
        try:
            fam, style = ImageFont.truetype(str(p), 10).getname()
        except OSError:
            continue
        # "Aptos Display" files report family "Aptos", style "Display Bold": drop the
        # folder's extra words so the style reads Regular / Bold
        extra = family[len(fam):].split() if family.lower().startswith(fam.lower()) else []
        if extra and not all(w in style.split() for w in extra):
            continue
        words = [w for w in style.split() if w not in extra] or ["Regular"]
        style = " ".join(words)
        if style in ("Regular", "Bold", "Italic", "Bold Italic"):
            found.setdefault(("Bold" in style, "Italic" in style), str(p))
    return found


@lru_cache(maxsize=None)
def font_file(family, bold=False, italic=False):
    """-> (path, stand_in_family or None). Falls back to a stand-in, then to Arial, Liberation
    Sans or DejaVu Sans; FileNotFoundError when none of those is installed."""
    fam = (family or DEFAULT_FALLBACK).strip()
    # A missing italic or bold cut is faked by PowerPoint from the next one down
    # (slanted or smeared), so measure that one.
    styles = [(bold, italic), (bold, False), (False, False)]
    candidates = [(fam, None), (FALLBACK.get(fam.lower(), DEFAULT_FALLBACK), True),
                  (DEFAULT_FALLBACK, True)] + [(name, True) for name in LAST_RESORT]
    for candidate, sub in candidates:
        reg, cloud = _registry(), _cloud(candidate)
        path = next((reg.get((candidate.lower(), b, i)) or cloud.get((b, i))
                     for b, i in styles if reg.get((candidate.lower(), b, i)) or cloud.get((b, i))),
                    None)
        if path and Path(path).exists():
            return path, (candidate if sub else None)
    raise FileNotFoundError("no usable font file: install Arial, Liberation Sans or DejaVu Sans")


@lru_cache(maxsize=256)
def _pil(family, size_pt, bold, italic=False):
    path, _ = font_file(family, bold, italic)
    return ImageFont.truetype(path, max(1, int(round(size_pt * SCALE))))


MARKUP_RE = re.compile(r"(\*\*.+?\*\*|\[\[.+?\]\]|!!.+?!!|\{\{.+?\}\}|\^\^.+?\^\^)")

def width_pt(text, family, size_pt, bold=False, italic=False):
    parts = MARKUP_RE.split(str(text))
    w = 0.0
    for p in parts:
        if not p:
            continue
        is_bold = p.startswith("**") and p.endswith("**") and len(p) > 4
        is_prim = p.startswith("[[") and p.endswith("]]") and len(p) > 4
        is_acc = p.startswith("!!") and p.endswith("!!") and len(p) > 4
        is_big = p.startswith("{{") and p.endswith("}}") and len(p) > 4
        if p.startswith("^^") and p.endswith("^^") and len(p) > 4:
            w += _pil(family, cite_size(size_pt), False, italic).getlength(p[2:-2]) / SCALE
        elif is_bold or is_prim or is_acc or is_big:
            content = p[2:-2]
            sz = big_size(size_pt) if is_big else size_pt
            w += _pil(family, sz, True if (bold or is_bold or is_prim or is_acc or is_big) else bold, italic).getlength(content) / SCALE
        else:
            w += _pil(family, size_pt, bold, italic).getlength(p) / SCALE
    return w


def line_height_pt(family, size_pt, bold=False, spacing=1.0):
    """Height of one line in a PowerPoint text box at 100% line spacing times `spacing`."""
    return size_pt * LINE_HEIGHT * spacing


def wrap(text, width_emu, family, size_pt, bold=False, italic=False):
    """Greedy word wrap, one list entry per rendered line. '\\n' starts a new paragraph."""
    limit = width_emu / EMU_PER_PT * WIDTH_SAFETY
    lines = []
    for para in str(text).split("\n"):
        words = para.split()
        if not words:
            lines.append("")
            continue
        cur = ""
        for w in words:
            trial = (cur + " " + w) if cur else w
            if width_pt(trial, family, size_pt, bold, italic) <= limit:
                cur = trial
                continue
            if cur:
                lines.append(cur)
            cur = w
            while width_pt(cur, family, size_pt, bold, italic) > limit and len(cur) > 1:
                # a single word wider than the box: PowerPoint breaks it by character
                cut = len(cur)
                while cut > 1 and width_pt(cur[:cut], family, size_pt, bold, italic) > limit:
                    cut -= 1
                lines.append(cur[:cut])
                cur = cur[cut:]
        lines.append(cur)
    return lines


@dataclass
class Fit:
    ok: bool
    size: float                        # chosen size (the minimum when it does not fit)
    lines: list = field(default_factory=list)
    height_emu: int = 0
    words_over: int = 0                # words to cut to fit at the minimum size
    stand_in: str = None               # fallback family used for measuring, if any

    def note(self, what="text"):
        if self.ok:
            return None
        return "%s does not fit at %gpt: cut about %d words" % (what, self.size, self.words_over)


def measure(text, width_emu, family, size_pt, bold=False, spacing=1.0, para_gap=0.0,
            italic=False):
    """-> (lines, height in EMU). `para_gap` is space after each paragraph but the last,
    as a fraction of the font size (PowerPoint's space-after, in points = gap * size)."""
    lines = wrap(text, width_emu, family, size_pt, bold, italic)
    paras = str(text).count("\n")
    h = 0.0
    for line in lines:
        line_size = big_size(size_pt) if "{{" in line and "}}" in line else size_pt
        h += line_height_pt(family, line_size, bold, spacing)
    h += paras * para_gap * size_pt
    return lines, int(h * EMU_PER_PT)


def splits(text, width_emu, family, size_pt, bold=False, italic=False):
    """True when a word is wider than the box, so PowerPoint would break it mid-word."""
    limit = width_emu / EMU_PER_PT * WIDTH_SAFETY
    plain = str(text).replace("[[", "").replace("]]", "").replace("!!", "")
    return any(width_pt(w, family, size_pt, bold, italic) > limit for w in plain.split())


def fit(text, width_emu, height_emu, family, max_pt=14, min_pt=MIN_PT, bold=False,
        spacing=1.0, max_lines=None, step=1.0, para_gap=0.0, italic=False):
    """Largest size in [min_pt, max_pt] at which `text` fits the box."""
    stand_in = font_file(family, bold, italic)[1]
    size = float(max_pt)
    while True:
        lines, h = measure(text, width_emu, family, size, bold, spacing, para_gap, italic)
        # a size that splits a word mid-way is no fit while a smaller one is still allowed
        split = size - step >= min_pt - 1e-9 and splits(text, width_emu, family, size, bold, italic)
        if not split and h <= height_emu and (max_lines is None or len(lines) <= max_lines):
            return Fit(True, size, lines, h, 0, stand_in)
        if size - step < min_pt - 1e-9:
            break
        size -= step
    words = str(text).split()
    keep = len(words)
    while keep > 0:
        l2, h2 = measure(" ".join(words[:keep]), width_emu, family, min_pt, bold, spacing,
                         para_gap, italic)
        if h2 <= height_emu and (max_lines is None or len(l2) <= max_lines):
            break
        keep -= 1
    return Fit(False, float(min_pt), lines, h, len(words) - keep, stand_in)


def common_size(texts, width_emu, height_emu, family, max_pt=14, min_pt=MIN_PT, bold=False,
                spacing=1.0, max_lines=None, para_gap=0.0, italic=False):
    """One size for a set of sibling boxes (cards in a row must match): the smallest fit."""
    fits = [fit(t, width_emu, height_emu, family, max_pt, min_pt, bold, spacing, max_lines,
                para_gap=para_gap, italic=italic) for t in texts]
    size = min(f.size for f in fits) if fits else max_pt
    return size, fits


def font_ok(family):
    """True when `family` itself (not a stand-in) has a font file on this machine."""
    try:
        _, stand_in = font_file(family)
    except FileNotFoundError:
        return False
    return stand_in is None
