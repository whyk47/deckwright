"""Generate the original blank 16:9 template that the demo uses (python-pptx defaults only)."""

from pathlib import Path

from pptx import Presentation
from pptx.util import Emu, Inches


def make(path):
    prs = Presentation()
    old_w = prs.slide_width
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    scale = prs.slide_width / old_w
    master = prs.slide_master
    # Master first. Read all four values before writing: a placeholder that inherits its
    # position gets zeros for the others as soon as one value is set.
    for part in list(master.slide_layouts) + [master]:
        boxes = [(ph, ph.left, ph.top, ph.width, ph.height) for ph in part.placeholders]
        for ph, left, top, width, height in boxes:
            if left is not None:
                ph.left, ph.top = Emu(int(left * scale)), top
                ph.width, ph.height = Emu(int(width * scale)), height
            if ph.placeholder_format.idx == 0:
                ph.left, ph.top = Inches(0.4), Inches(0.25)
                ph.width, ph.height = Inches(12.5), Inches(0.85)
    props = prs.core_properties
    props.title, props.author, props.last_modified_by = "Blank 16:9", "deckwright", "deckwright"
    Path(path).parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(path))


if __name__ == "__main__":
    make(Path(__file__).resolve().parents[1] / "templates" / "blank-16x9.pptx")
