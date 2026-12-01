"""
render.py - export a deck's slides to PNG through PowerPoint, and tile them into a sheet.

The pixels are the only place some defects exist (text clipped by a neighbour, a
marker half outside its frame), so every build is looked at before it is called
done. PowerPoint does the rendering, so what is exported is what an audience sees. Windows only.

    deckwright render DECK.pptx [--out DIR] [--slides 1,3-5] [--width 1600]

Writes DIR/slide-NN.png and DIR/sheet.png (a labelled contact sheet).
"""

import sys
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont


def parse_range(text, n):
    if not text:
        return list(range(1, n + 1))
    out = []
    for part in str(text).split(","):
        if "-" in part:
            a, b = part.split("-")
            out += range(int(a), int(b) + 1)
        else:
            out.append(int(part))
    return [i for i in out if 1 <= i <= n]


def export(pptx, outdir, width=1600, slides=None):
    """-> list of PNG paths, one per exported slide (16:9 height from width)."""
    if sys.platform != "win32":
        raise RuntimeError("render needs Windows with Microsoft PowerPoint and pywin32")
    from deckwright.comlock import powerpoint
    with powerpoint():
        return _export(pptx, outdir, width, slides)


def _export(pptx, outdir, width, slides):
    import pythoncom
    import win32com.client
    pythoncom.CoInitialize()
    outdir = Path(outdir).resolve()
    outdir.mkdir(parents=True, exist_ok=True)
    app = win32com.client.Dispatch("PowerPoint.Application")
    pres = app.Presentations.Open(str(Path(pptx).resolve()), ReadOnly=True, WithWindow=False)
    pngs = []
    try:
        ratio = pres.PageSetup.SlideHeight / pres.PageSetup.SlideWidth
        for i in parse_range(slides, pres.Slides.Count):
            p = outdir / ("slide-%02d.png" % i)
            pres.Slides(i).Export(str(p), "PNG", width, int(round(width * ratio)))
            pngs.append(p)
    finally:
        pres.Close()
    return pngs


def sheet(pngs, out, cols=3, thumb_w=640, labels=None):
    """Tile PNGs into one labelled contact sheet."""
    if not pngs:
        return None
    thumbs = []
    for p in pngs:
        im = Image.open(p).convert("RGB")
        h = int(im.height * thumb_w / im.width)
        thumbs.append(im.resize((thumb_w, h), Image.LANCZOS))
    th = max(t.height for t in thumbs)
    pad, cap = 12, 22
    rows = (len(thumbs) + cols - 1) // cols
    W = cols * thumb_w + (cols + 1) * pad
    H = rows * (th + cap) + (rows + 1) * pad
    canvas = Image.new("RGB", (W, H), (235, 235, 235))
    draw = ImageDraw.Draw(canvas)
    try:
        font = ImageFont.truetype("arial.ttf", 15)
    except OSError:
        font = ImageFont.load_default()
    for k, t in enumerate(thumbs):
        r, c = divmod(k, cols)
        x = pad + c * (thumb_w + pad)
        y = pad + r * (th + cap + pad)
        label = labels[k] if labels else Path(pngs[k]).stem
        draw.text((x, y), label, fill=(40, 40, 40), font=font)
        canvas.paste(t, (x, y + cap))
    canvas.save(out)
    return Path(out)


def main(argv=None):
    import argparse
    ap = argparse.ArgumentParser(description="export slides to PNG + contact sheet")
    ap.add_argument("deck")
    ap.add_argument("--out", help="default: <deck>_png next to the deck")
    ap.add_argument("--slides", help="e.g. 1,3-5 (default: all)")
    ap.add_argument("--width", type=int, default=1600)
    a = ap.parse_args(argv)
    out = Path(a.out) if a.out else Path(a.deck).with_name(Path(a.deck).stem + "_png")
    pngs = export(a.deck, out, a.width, a.slides)
    s = sheet(pngs, out / "sheet.png")
    print("exported %d slides -> %s (sheet: %s)" % (len(pngs), out, s))
    return 0


if __name__ == "__main__":
    sys.exit(main())
