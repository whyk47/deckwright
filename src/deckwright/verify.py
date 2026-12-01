"""
verify.py - deterministic checks on a built deck. Exit 0 pass, 1 fail.

    deckwright verify DECK.pptx [--no-com]

Reads DECK.pptx and the DECK.pptx.build.json written by `build`, and fails on:

  inside      a drawn shape leaves its layout's content box
  title       a slide without a topic sentence, or one over 20 words
  sources     a slide whose figures are facts carries no sources line
  min-size    drawn text below the floor (^^citation^^ runs: below 7pt)
  overlap     two drawn text shapes overlap
  palette     a fill, line or text colour that is not a template colour or a tint /
              shade of one
  text-colour text that is not black, white or a palette colour (no greys, no tints)
  number      the layout defines a page number and the slide lacks it
  tracker     the tracker's highlighted cell is not the slide's section
  frame       (generated frame) the logo is off the right guide or not centred on the
              topic sentence; the sources are off the left guide or not on the tracker's
              row; a frame shape leaves the guides; frame text under 12pt (the sources
              line: under 10pt) or not black, white or a palette colour
  icon-repeat the same icon (same image bytes, both sides under 1.3in) drawn twice on one
              slide
  drawing     an issue a component recorded while drawing (text cut, image missing)
  overflow    (PowerPoint) text taller than its box, or a table grown past its region

Checks that need judgement (is the exhibit the right one, is the argument sound) are
not here: look at the rendered slides.
"""

import importlib.util
import json
import re
import sys
from dataclasses import dataclass
from pathlib import Path

from pptx import Presentation
from pptx.enum.dml import MSO_COLOR_TYPE, MSO_FILL
from pptx.enum.shapes import MSO_SHAPE_TYPE, PP_PLACEHOLDER
from pptx.oxml.ns import qn

from deckwright import contract as contract_mod   # noqa: E402

EMU_IN = 914400
TOL = int(0.02 * EMU_IN)
MIN_PT = 12                         # floor for drawn text; ^^citation^^ runs keep 7pt
SOURCE_PT = 9                       # the frame's sources line floor
TITLE_WORDS_MAX = 20
FURNITURE_NAMES = ("Sources (fallback)",)
FRAME = "Furniture: "
CITE = re.compile(r"^\(.+, (\d{4}[a-z]?|n\.d\.)\)$"    # ^^(Author, 2024)^^ runs: small by design, floor 7pt
                  r"|^Source: .+\((\d{4}[a-z]?|n\.d\.)\)$")   # a chart's own source line, same size


@dataclass
class Finding:
    slide: int
    id: str
    check: str
    message: str
    level: str = "FAIL"

    def __str__(self):
        return "%s s%02d %-4s %-8s %s" % (self.level, self.slide, self.id, self.check, self.message)


def _hex(c):
    return str(c).upper()


def on_palette(hexc, bases, tol=3):
    """True if hexc is a base colour, or a mix of one with white or black."""
    c = [int(hexc[i:i + 2], 16) for i in (0, 2, 4)]
    for b in bases:
        p = [int(b[i:i + 2], 16) for i in (0, 2, 4)]
        for target in (255, 0):
            span = [target - x for x in p]
            k = max(range(3), key=lambda i: abs(span[i]))
            if span[k] == 0:
                if all(abs(x - y) <= tol for x, y in zip(c, p)):
                    return True
                continue
            f = (c[k] - p[k]) / float(span[k])
            if not -0.01 <= f <= 1.01:
                continue
            if all(abs(p[i] + span[i] * f - c[i]) <= tol for i in range(3)):
                return True
    return False


def _colours(sh):
    """(what, hex) for every explicit RGB colour on a drawn shape."""
    out = []
    try:
        if sh.fill.type == MSO_FILL.SOLID and sh.fill.fore_color.type == MSO_COLOR_TYPE.RGB:
            out.append(("fill", _hex(sh.fill.fore_color.rgb)))
    except (AttributeError, TypeError, NotImplementedError):
        pass
    try:
        ln = sh.line
        if ln.fill.type == MSO_FILL.SOLID and ln.color.type == MSO_COLOR_TYPE.RGB:
            out.append(("line", _hex(ln.color.rgb)))
    except (AttributeError, TypeError, NotImplementedError):
        pass
    frames = []
    if sh.has_text_frame:
        frames.append(sh.text_frame)
    if getattr(sh, "has_table", False) and sh.has_table:
        for row in sh.table.rows:
            for cell in row.cells:
                frames.append(cell.text_frame)
                if cell.fill.type == MSO_FILL.SOLID and cell.fill.fore_color.type == MSO_COLOR_TYPE.RGB:
                    out.append(("cell fill", _hex(cell.fill.fore_color.rgb)))
    for tf in frames:
        for p in tf.paragraphs:
            for r in p.runs:
                if r.font.color and r.font.color.type == MSO_COLOR_TYPE.RGB:
                    out.append(("text", _hex(r.font.color.rgb)))
    return out


def _run_sizes(sh):
    frames = [sh.text_frame] if sh.has_text_frame else []
    if getattr(sh, "has_table", False) and sh.has_table:
        frames += [c.text_frame for row in sh.table.rows for c in row.cells]
    for tf in frames:
        for p in tf.paragraphs:
            for r in p.runs:
                if r.font.size is not None and r.text.strip():
                    yield r.font.size.pt, r.text


def _box(sh):
    return contract_mod.Box(sh.left, sh.top, sh.left + sh.width, sh.top + sh.height)


def _has_text(sh):
    if sh.has_text_frame and sh.text_frame.text.strip():
        return True
    return bool(getattr(sh, "has_table", False) and sh.has_table)


def _overlap(a, b):
    w = min(a.right, b.right) - max(a.left, b.left)
    h = min(a.bottom, b.bottom) - max(a.top, b.top)
    return w > TOL and h > TOL


def _mid_y(b):
    return (b.top + b.bottom) / 2.0


def text_ok(hexc, solid):
    """Text is black, white or one of the template's own colours, exactly."""
    return hexc in solid


def _text_colour_findings(sh, solid):
    return [("text-colour", "text #%s on '%s' is not black, white or a palette colour" % (hexc, sh.name))
            for what, hexc in _colours(sh) if what == "text" and not text_ok(hexc, solid)]


def _chart_findings(sh):
    """A native chart in the house style: no default title or legend (the component draws its
    own), text at 12pt or more, and data labels in place of a value axis."""
    if not getattr(sh, "has_chart", False) or not sh.has_chart:
        return []
    ch = sh.chart
    out = []
    if ch.has_legend:
        out.append(("chart", "FAIL", "'%s' uses the default legend: draw it as its own element" % sh.name))
    if ch.has_title:
        out.append(("chart", "FAIL", "'%s' uses the default title: draw it as its own element" % sh.name))
    sizes = [int(e.get("sz")) / 100.0 for e in ch._chartSpace.iter()
             if e.get("sz") and e.tag in (qn("a:defRPr"), qn("a:rPr"))]
    small = [z for z in sizes if z < MIN_PT - 0.01]
    if small:
        out.append(("chart", "FAIL", "'%s' has %gpt chart text" % (sh.name, min(small))))
    for ax in ch._chartSpace.iter(qn("c:valAx")):
        d = ax.find(qn("c:delete"))
        if d is None or d.get("val", "1") in ("0", "false"):     # <c:delete/> alone means deleted
            out.append(("chart", "WARN", "'%s' shows its value axis: label the data instead" % sh.name))
            break
    return out


def _frame_findings(sl, layout, frame, section, solid=None):
    """Generated-frame rules: logo on the right guide and centred on
    the topic sentence; sources on the left guide, on the tracker's row; every frame shape
    inside the guides; the lit tracker stage is the slide's."""
    out = []
    left, right = frame.get("left"), frame.get("right")
    band = frame.get("band") if str(section).lower() == "appendix" else None
    if band:                            # `appendix_band`: the sources start clear of the band
        left = max(left, band + int(0.18 * EMU_IN)) if left is not None else None
    shapes = [sh for sh in layout.shapes if sh.name.startswith(FRAME)]
    shapes += [sh for sh in sl.shapes if sh.name.startswith(FRAME)
               and not sh.name.startswith(FRAME + "Palette")]      # parked off the slide on purpose
    by = lambda n: [sh for sh in shapes if sh.name == FRAME + n]
    title = next(iter(layout.placeholders), None)      # the frame keeps only the topic sentence
    for lg in by("Logo"):
        b = _box(lg)
        if right is not None and abs(b.right - right) > TOL:
            out.append(("frame", "logo ends at %.2fin, not on the right guide %.2fin" % (b.right / EMU_IN, right / EMU_IN)))
        if title is not None and abs(_mid_y(b) - _mid_y(_box(title))) > TOL:
            out.append(("frame", "logo is not centred on the topic sentence"))
    row = [sh for sh in shapes if sh.name in (FRAME + "Tracker", FRAME + "Tracker active", FRAME + "Slide number")]
    for src in by("Sources"):
        b = _box(src)
        if left is not None and abs(b.left - left) > TOL:
            out.append(("frame", "sources start at %.2fin, not on the left guide" % (b.left / EMU_IN)))
        if row and not frame.get("sources_above") and any(abs(_mid_y(b) - _mid_y(_box(r))) > TOL for r in row):
            out.append(("frame", "sources are not on the tracker's row"))
        if any(_overlap(b, _box(r)) for r in row):
            out.append(("frame", "sources run into the tracker"))
    if left is not None and right is not None:
        for sh in shapes:
            b = _box(sh)
            if (frame.get("title_bar") and sh.name.endswith("Title bar")) or (
                    band and sh.name.endswith(("Appendix band", "Appendix label"))):
                continue                    # `title_bar:` pins it to the slide corner, as the template does
            if b.left < left - TOL or b.right > right + TOL:
                out.append(("frame", "'%s' leaves the guides" % sh.name))
    for sh in shapes:
        # a profile may set a smaller sources line (deck: sources_pt)
        floor = min(SOURCE_PT, frame.get("sources_pt") or SOURCE_PT) if sh.name == FRAME + "Sources" else MIN_PT
        small = [(z, t) for z, t in _run_sizes(sh) if z < floor - 0.01]
        if small:
            out.append(("min-size", "%gpt frame text '%s' (floor %gpt)" % (small[0][0], small[0][1][:30], floor)))
        if solid is not None:
            out += _text_colour_findings(sh, solid)
    lit = [sh for sh in shapes if sh.name == FRAME + "Tracker active"]
    lit_text = lit[0].text_frame.text if lit else None
    want = "Appendix" if section.lower() == "appendix" else (frame.get("stage_of") or {}).get(section)
    if lit_text != want and not band:     # the appendix band replaces the tracker
        out.append(("tracker", "lights '%s', slide is in '%s' (stage '%s')" % (lit_text, section, want)))
    return out


ICON_MAX = int(1.3 * EMU_IN)        # a picture under this on both sides is an icon


def _icon_repeats(drawn, slide_w, slide_h):
    """One message per icon-sized picture (same image bytes) drawn more than once on a slide.
    Skipped: frame furniture (not in `drawn`) and shapes off the slide."""
    seen = {}
    for sh in drawn:
        if sh.shape_type != MSO_SHAPE_TYPE.PICTURE:
            continue
        b = _box(sh)
        if b.width > ICON_MAX or b.height > ICON_MAX or b.width <= 0 or b.height <= 0:
            continue
        if b.right <= 0 or b.bottom <= 0 or b.left >= slide_w or b.top >= slide_h:
            continue
        try:
            key = sh.image.sha1
        except (AttributeError, ValueError, KeyError):
            continue
        seen.setdefault(key, []).append(sh)
    return ["the same icon is drawn %d times (%s...); every icon on a slide must be different"
            % (len(v), key[:8]) for key, v in seen.items() if len(v) > 1]


def check(deck_path, com=True):
    deck_path = Path(deck_path)
    rep_path = Path(str(deck_path) + ".build.json")
    report = json.loads(rep_path.read_text(encoding="utf-8")) if rep_path.exists() else {"slides": []}
    by_order = report.get("slides", [])
    c = contract_mod.read_contract(deck_path)
    prs = Presentation(str(deck_path))
    findings = []

    master = c.master
    bases = set(master.palette) | set(master.theme.values()) | {"FFFFFF", "000000"}
    bases |= set(v.upper() for v in (report.get("roles") or {}).values() if isinstance(v, str))
    # text: the template's colours and the roles that are text colours, not the grey ones
    solid = set(master.palette) | set(master.theme.values()) | {"FFFFFF", "000000"}
    solid |= set(v.upper() for k, v in (report.get("roles") or {}).items()
                 if k in ("primary", "secondary", "accent", "text") and isinstance(v, str))
    # the calm `deep` tone of each one (style.deep): a loud red heading set as a wine, by design
    from deckwright.style import deep
    solid |= {deep(v) for v in solid}
    sections = report.get("tracker") or []
    generated = report.get("furniture") == "generated"
    frame = report.get("frame") or {}

    for n, sl in enumerate(prs.slides, 1):
        meta = by_order[n - 1] if n - 1 < len(by_order) else {}
        sid = meta.get("id", "s%d" % n)

        def fail(chk, msg):
            findings.append(Finding(n, sid, chk, msg))

        layout = sl.slide_layout
        mi = next(i for i, m in enumerate(prs.slide_masters) if m.part is layout.slide_master.part)
        try:
            li = c.layout(layout.name, mi)
        except KeyError:
            fail("inside", "layout '%s' not in the contract" % layout.name)
            continue
        box = contract_mod.Box(*meta["content"]) if meta.get("content") else li.content

        is_cover = meta.get("component") == "cover"

        # what the slide shows, not what the build meant to write
        if li.title_idx is not None:
            ph = [p for p in sl.placeholders if p.placeholder_format.idx == li.title_idx]
            title = ph[0].text_frame.text if ph else ""
        else:
            title = meta.get("title", "")
        if not is_cover:
            if not title.strip():
                fail("title", "no topic sentence")
            elif len(title.split()) > TITLE_WORDS_MAX:
                fail("title", "%d words (max %d)" % (len(title.split()), TITLE_WORDS_MAX))

        texts = [sh for sh in sl.shapes if sh.has_text_frame]
        has_src = any(sh.text_frame.text.strip().startswith("Source") for sh in texts)
        if meta.get("needs_source") and not has_src:
            fail("sources", "figures on the slide but no sources line")

        if li.number == "placeholder" and not is_cover and not any(
                p.placeholder_format.type == PP_PLACEHOLDER.SLIDE_NUMBER for p in sl.placeholders):
            fail("number", "layout has a page number; slide does not")

        sec = meta.get("section", "")
        if generated and sec.lower() != "none" and not is_cover and any(sh.name.startswith(FRAME) for sh in layout.shapes):
            for chk, msg in _frame_findings(sl, layout, frame, sec, solid):
                fail(chk, msg)
        elif li.tracker and li.tracker.highlight is not None and meta.get("section") in sections and not is_cover:
            cell = li.tracker.cells[li.tracker.highlight] if li.tracker.highlight < len(li.tracker.cells) else None
            if cell != meta.get("section"):
                fail("tracker", "highlights '%s', slide is in '%s'" % (cell, meta.get("section")))

        drawn = [sh for sh in sl.shapes if not sh.is_placeholder and sh.name not in FURNITURE_NAMES
                 and not sh.name.startswith(FRAME)]
        for sh in drawn:
            b = _box(sh)
            if b.left < box.left - TOL or b.top < box.top - TOL or \
                    b.right > box.right + TOL or b.bottom > box.bottom + TOL:
                fail("inside", "'%s' at %s leaves the content box %s" % (sh.name, b.inches(), box.inches()))
            for size, text in _run_sizes(sh):
                if size < MIN_PT - 0.01 and not (CITE.match(text.strip()) and size >= 7):
                    fail("min-size", "%gpt text '%s'" % (size, text[:30]))
                    break
            for what, hexc in _colours(sh):
                if not on_palette(hexc, bases):
                    fail("palette", "%s #%s on '%s' is not a template colour" % (what, hexc, sh.name))
            for chk, msg in _text_colour_findings(sh, solid):
                fail(chk, msg)
            for chk, level, msg in _chart_findings(sh):
                findings.append(Finding(n, sid, chk, msg, level))
            if not is_cover and getattr(sh, "has_text_frame", False):
                try:
                    if getattr(sh, "fill", None) and sh.fill.type == MSO_FILL.SOLID:
                        w_in = sh.width / EMU_IN
                        h_in = sh.height / EMU_IN
                        if (w_in >= 1.99 and h_in >= 1.49) or (h_in >= 1.99 and w_in >= 1.49):
                            text_area = sum(len(text.strip()) * size * size * 0.55 for size, text in _run_sizes(sh))
                            shape_area = (sh.width / 12700.0) * (sh.height / 12700.0)
                            if shape_area > 0:
                                ratio = text_area / shape_area
                                if ratio < 0.12:
                                    findings.append(Finding(n, sid, "sparse-box", "'%s' text covers less than 12%% of its area" % sh.name, "WARN"))
                except Exception:
                    pass
        # an overlay a component lays over its own ghosted content on purpose is named so
        textual = [sh for sh in drawn if _has_text(sh) and "(overlap ok)" not in sh.name]
        for i, a in enumerate(textual):
            for b in textual[i + 1:]:
                if _overlap(_box(a), _box(b)):
                    fail("overlap", "'%s' overlaps '%s'" % (a.name, b.name))

        for msg in _icon_repeats(drawn, prs.slide_width, prs.slide_height):
            fail("icon-repeat", msg)

        for issue in meta.get("issues", []):
            fail("drawing", issue)

    if com:
        findings += _com_overflow(deck_path, by_order, c)
    return findings


_PPT = {"app": None, "quit_registered": False}


def _ppt_app():
    """One PowerPoint instance shared by every COM pass in this process.

    Dispatching and quitting a fresh app per check() call made proxy releases
    race the dead server (RPC_E_DISCONNECTED, 0x80010108), which can make a
    process exit 1 after all its work succeeded. The app is created
    once, reused by every check() call, and quit only at process exit."""
    import atexit
    import pythoncom
    import win32com.client
    if _PPT["app"] is not None:
        return _PPT["app"]

    def _ppt_pids():
        import subprocess
        out = subprocess.run(["tasklist", "/NH", "/FI", "IMAGENAME eq POWERPNT.EXE",
                              "/FO", "CSV", "/Headers", "NO"], capture_output=True, text=True)
        pids = set()
        for line in out.stdout.splitlines():
            parts = [p.strip('"') for p in line.split(",")]
            if len(parts) >= 2 and parts[1].isdigit():
                pids.add(int(parts[1]))
        return pids

    def _ppt_visible_pids():
        """PIDs that own a visible top-level window (the user's open decks)."""
        import ctypes
        visible = set()

        def _cb(hwnd, _):
            if ctypes.windll.user32.IsWindowVisible(hwnd):
                pid = ctypes.c_ulong(0)
                ctypes.windll.user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
                if pid.value:
                    visible.add(pid.value)
            return True

        EnumWindowsProc = ctypes.WINFUNCTYPE(ctypes.c_int, ctypes.c_void_p, ctypes.c_void_p)
        ctypes.windll.user32.EnumWindows(EnumWindowsProc(_cb), None)
        return visible

    pythoncom.CoInitialize()
    before = _ppt_pids()
    app = _PPT["app"] = win32com.client.Dispatch("PowerPoint.Application")

    def _quit_app(_app=app):
        try:
            _app.Quit()
        except Exception:
            pass
        # Teardown is asynchronous: the process can outlive the Quit() RPC by
        # minutes. If an instance we created is
        # still up after 45 s, terminate it so a hung PowerPoint never blocks the
        # next comlock user. Guards: skip PIDs that existed at Dispatch time
        # (the user's) and PIDs with a visible window (a deck the user has
        # open); our instances run WithWindow=False, so a visible window always
        # means "not ours".
        try:
            import time
            import subprocess
            for _ in range(90):                     # up to 45 s, exit early when clean
                if not (_ppt_pids() - before):
                    break
                time.sleep(0.5)
            for pid in _ppt_pids() - before - _ppt_visible_pids():
                subprocess.run(["taskkill", "/F", "/PID", str(pid)],
                               capture_output=True)
                print("WARN: terminated POWERPNT %d still alive 45s after quit"
                      % pid)
        except Exception:
            pass
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass

    if not _PPT["quit_registered"]:
        _PPT["quit_registered"] = True
        atexit.register(_quit_app)
    return app


def _com_overflow(deck_path, by_order, c, attempts=2):
    """Ask PowerPoint itself: text taller than its frame, tables grown past their region.

    PowerPoint automation fails now and then (another process driving it, a slow start);
    the check is retried once, and if it still cannot run it becomes a finding of its own,
    so a deck is never passed on a check that did not happen."""
    try:
        import pythoncom
        import win32com.client  # noqa: F401
    except ImportError:
        return []
    import time
    err = None
    for k in range(attempts):
        try:
            from deckwright.comlock import powerpoint
            with powerpoint():
                return _com_pass(deck_path, by_order)
        except Exception as e:                      # pywintypes.com_error, AttributeError on a dead proxy
            # str() only: the exception object keeps a traceback that references the
            # COM proxies, so holding it leaks them into the next test's COM session.
            err = str(e)
            _PPT["app"] = None                       # stale app: re-dispatch on the retry
            time.sleep(2 + 3 * k)
    return [Finding(0, "deck", "com", "PowerPoint overflow check did not run (%s); rerun verify"
                    % str(err).splitlines()[0][:120]) if err else
            Finding(0, "deck", "com", "PowerPoint overflow check did not run; rerun verify")]


def _com_pass(deck_path, by_order):
    out = []
    app = _ppt_app()
    pres = app.Presentations.Open(str(deck_path.resolve()), ReadOnly=True, WithWindow=False)
    prs = Presentation(str(deck_path))
    try:
        for n in range(1, pres.Slides.Count + 1):
            s = pres.Slides(n)
            sid = by_order[n - 1]["id"] if n - 1 < len(by_order) else "s%d" % n
            py_heights = {sh.shape_id: sh.height for sh in prs.slides[n - 1].shapes}
            for i in range(1, s.Shapes.Count + 1):
                sh = s.Shapes(i)
                if sh.HasTable:
                    designed = py_heights.get(sh.Id, 0) / 12700.0
                    if sh.Height > designed + 2:
                        out.append(Finding(n, sid, "overflow", "table '%s' grew %.2fin past its region"
                                           % (sh.Name, (sh.Height - designed) / 72.0)))
                    continue
                if not sh.HasTextFrame or not sh.TextFrame.HasText:
                    continue
                if sh.Left >= prs.slide_width / 12700.0:
                    continue
                tf = sh.TextFrame
                inner = sh.Height - tf.MarginTop - tf.MarginBottom
                bound = tf.TextRange.BoundHeight
                if tf.AutoSize == 0 and bound > inner + 1.5:
                    out.append(Finding(n, sid, "overflow", "'%s' text is %.2fin taller than its box"
                                       % (sh.Name, (bound - inner) / 72.0)))
    finally:
        # Close the presentation; do not quit the app - this process reuses it for
        # the next check() call, and the atexit handler quits it once. Dropping the
        # presentation/shape proxies against the live app keeps their Release RPCs
        # from hitting a dead server (RPC_E_DISCONNECTED).
        try:
            pres.Close()
        except Exception:
            pass
        pres = s = sh = tf = None
        try:
            import gc
            gc.collect()
        except Exception:
            pass
    return out


def main(argv=None):
    import argparse
    ap = argparse.ArgumentParser(description="deterministic checks on a built deck")
    ap.add_argument("deck")
    ap.add_argument("--no-com", action="store_true", help="skip the PowerPoint overflow check")
    a = ap.parse_args(argv)
    com = not a.no_com
    if com and importlib.util.find_spec("win32com") is None:
        com = False
        print("NOTE: PowerPoint overflow check skipped (needs Windows, Office and pywin32)")
    findings = check(a.deck, com=com)
    for f in findings:
        print(str(f).encode("ascii", "replace").decode("ascii"))
    fails = [f for f in findings if f.level == "FAIL"]
    checks = sorted({f.check for f in fails})
    print("%s: %d findings%s" % ("FAIL" if fails else "PASS", len(fails),
                                 (" (" + ", ".join(checks) + ")") if checks else ""))
    return 1 if fails else 0


if __name__ == "__main__":
    sys.exit(main())
