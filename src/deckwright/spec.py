"""
spec.py - slide outline (.md) -> DeckSpec, validated against each component's SCHEMA.

A slide is a heading followed by one fenced ```deck block (YAML):

    ### S3 - Insight
    **Headline:** Most trial users stop before they place a second order
    ```deck
    section: Insights
    layout: left-right 40/60
    left:  {component: funnel, stages: [...], drop_off_at: 2}
    right: {component: quote, quote: "..."}
    sources: ["Invented example data"]
    ```

The title is the block's `title:`, else the `**Headline:**` / `**Topic sentence:**` line
under the heading. A block whose top-level key is `deck:` holds deck-wide settings
(template, master, sections and the frame options). Fences inside longer fences (a ````markdown example)
are not read, so documentation examples never become slides.

Nothing here draws. `check()` returns every error and warning, each naming the file
line, the slide, the region and the input, so the outline can be fixed before a build.
"""

import difflib
import re
from dataclasses import dataclass, field
from pathlib import Path

import yaml

from deckwright import components                      # noqa: E402
from deckwright import furniture                       # noqa: E402
from deckwright.schema import has_number, has_source   # noqa: E402

HEADING = re.compile(r"^(#{1,6})\s+(.*?)\s*#*\s*$")
FENCE = re.compile(r"^\s{0,3}(`{3,}|~{3,})\s*([\w-]*)")
TITLE_LINE = re.compile(r"^\s*(?:-\s*)?\*\*(?:Headline|Topic sentence|Title)\b[^*]*\*\*:?\s*(.+)$", re.I)
SLIDE_ID = re.compile(r"^(S\d+[a-z]?)\b", re.I)

SPECIAL_SECTIONS = ("appendix", "none")        # none: title / divider / closing slides
SLIDE_KEYS = ("section", "layout", "sources", "title", "notes", "id", "template_layout", "unapproved")
DECK_KEYS = ("template", "master", "sections", "output", "roles", "icons",
             "furniture", "tracker", "tracker_style", "logo", "top_divider", "bottom_divider", "content_to_frame", "title_pt", "title_margin",
             "font", "palette_extra", "big_pt",
             "profile", "title_size", "frame_colour", "tracker_font", "tracker_pt", "tracker_current_pt",
             "sources_pt", "sources_label", "sources_colour", "sources_above", "title_bar", "appendix_band", "component_defaults",
             "approved")
TITLE_WORDS_MAX = 20                           # a topic sentence longer than this gets a warning


@dataclass
class Layout:
    kind: str                  # full | left-right | top-body | grid | columns | rows | areas
    regions: list
    ratio: tuple = ()          # left-right widths in percent, e.g. (40, 60)
    banner: bool = False       # "+ banner": a strip region `banner` across the foot
    rows: tuple = ()           # areas: row height weights
    cols: tuple = ()           # areas: column width weights
    areas: dict = field(default_factory=dict)   # areas: name -> (row0, col0, row1, col1), inclusive


AREA_NAME = re.compile(r"^[a-z][a-z0-9_]*$")


def parse_areas(spec):
    """A free segmentation of the slide, CSS grid-template-areas style:

        layout:
          areas: |
            kpis  kpis  kpis
            chart chart capex
            users users capex
          rows: [25, 45, 30]        # optional height weights, default equal
          cols: [35, 30, 35]        # optional width weights, default equal
          banner: true              # optional takeaway strip across the foot (or slim: one line)

    Each name must cover a rectangle of cells; '.' leaves a cell empty. Region names are the
    area names. Raises ValueError with a readable message."""
    raw = spec.get("areas")
    lines = raw.splitlines() if isinstance(raw, str) else list(raw or [])
    if isinstance(raw, str) and "/" in raw and len(lines) == 1:
        lines = raw.split("/")                       # one-line form: "a a b / c d b"
    grid_ = [str(l).split() for l in lines if str(l).strip()]
    if not grid_:
        raise ValueError("areas: give one line per row, names separated by spaces")
    ncol = len(grid_[0])
    if any(len(r) != ncol for r in grid_):
        raise ValueError("areas: every row needs the same number of cells (%s)"
                         % ", ".join(str(len(r)) for r in grid_))
    rows = tuple(spec.get("rows") or [1] * len(grid_))
    cols = tuple(spec.get("cols") or [1] * ncol)
    if len(rows) != len(grid_) or len(cols) != ncol:
        raise ValueError("areas: rows needs %d weights and cols %d (got %d and %d)"
                         % (len(grid_), ncol, len(rows), len(cols)))
    if any(not isinstance(w, (int, float)) or w <= 0 for w in rows + cols):
        raise ValueError("areas: rows and cols weights must be positive numbers")
    cells = {}
    for r, row in enumerate(grid_):
        for c, name in enumerate(row):
            if name == ".":
                continue
            name = name.lower()
            if not AREA_NAME.match(name) or name in SLIDE_KEYS or name == "banner":
                raise ValueError("areas: '%s' cannot name a region (letters, digits, _; not a slide key "
                                 "or 'banner')" % name)
            cells.setdefault(name, []).append((r, c))
    areas = {}
    for name, cs in cells.items():
        r0, r1 = min(r for r, _ in cs), max(r for r, _ in cs)
        c0, c1 = min(c for _, c in cs), max(c for _, c in cs)
        if len(cs) != (r1 - r0 + 1) * (c1 - c0 + 1):
            raise ValueError("areas: '%s' is not a rectangle; split it into two names" % name)
        areas[name] = (r0, c0, r1, c1)
    regions = list(areas)
    lay = Layout("areas", regions, rows=rows, cols=cols, areas=areas)
    if spec.get("banner"):
        lay.regions = regions + ["banner"]
        lay.banner = spec["banner"]
    unknown = set(spec) - {"areas", "rows", "cols", "banner"}
    if unknown:
        raise ValueError("areas layout: unknown key(s) %s (use areas, rows, cols, banner)"
                         % ", ".join(sorted(unknown)))
    return lay


def parse_layout(text):
    """'left-right 40/60' -> Layout. Raises ValueError with a readable message.
    Any layout may end in '+ banner' to add a `banner` strip region across the foot.
    A mapping with `areas:` is a free segmentation (parse_areas)."""
    if isinstance(text, dict):
        return parse_areas(text)
    t = " ".join(str(text or "full").lower().split())
    m = re.fullmatch(r"(.*?) ?\+ ?banner", t)
    if m:
        lay = parse_layout(m.group(1) or "full")
        lay.regions = lay.regions + ["banner"]
        lay.banner = True
        return lay
    if t == "full":
        return Layout("full", ["body"])
    m = re.fullmatch(r"left-right(?: (\d+)/(\d+))?", t)
    if m:
        a, b = (int(m.group(1)), int(m.group(2))) if m.group(1) else (50, 50)
        if a + b != 100 or min(a, b) < 20:
            raise ValueError("left-right %d/%d: the split must add to 100, each side >= 20" % (a, b))
        return Layout("left-right", ["left", "right"], (a, b))
    if t == "top-body":
        return Layout("top-body", ["top", "body"])
    if t == "2x2":
        return Layout("grid", ["tl", "tr", "bl", "br"])
    m = re.fullmatch(r"(columns|rows) (\d)", t)
    if m and 2 <= int(m.group(2)) <= 5:
        n = int(m.group(2))
        p = "c" if m.group(1) == "columns" else "r"
        return Layout(m.group(1), ["%s%d" % (p, i) for i in range(1, n + 1)])
    raise ValueError("unknown layout '%s' (use full | left-right [a/b] | top-body | 2x2 | "
                     "columns N | rows N, N 2-5; any of them + banner; or a mapping with areas:)" % text)


@dataclass
class Region:
    name: str
    component: str
    inputs: dict


@dataclass
class SlideSpec:
    id: str
    heading: str
    line: int                  # 1-based line of the deck block's opening fence
    title: str = ""
    section: str = ""
    layout: Layout = None
    regions: list = field(default_factory=list)
    sources: list = field(default_factory=list)
    notes: str = ""
    template_layout: str = ""       # force a template layout by name
    unapproved: str = ""            # why this slide may use an element outside `approved:`


@dataclass
class Issue:
    level: str                 # error | warning | info
    line: int
    where: str                 # "S7 right (funnel)"
    message: str

    def __str__(self):
        return "%s line %d  %s: %s" % (self.level.upper(), self.line, self.where, self.message)


@dataclass
class DeckSpec:
    path: str
    settings: dict = field(default_factory=dict)
    slides: list = field(default_factory=list)
    issues: list = field(default_factory=list)

    @property
    def errors(self):
        return [i for i in self.issues if i.level == "error"]

    @property
    def warnings(self):
        return [i for i in self.issues if i.level == "warning"]

    def sections(self):
        """Tracker sections in deck order: declared, else first appearance."""
        declared = self.settings.get("sections")
        if declared:
            return [str(s) for s in declared]
        out = []
        for s in self.slides:
            if any(r.component == "cover" for r in s.regions):
                continue
            if s.section and s.section.lower() not in SPECIAL_SECTIONS and s.section not in out:
                out.append(s.section)
        return out


def _blocks(lines):
    """Yield (heading_text, heading_line, context_lines, block_line, block_text)."""
    heading, heading_line, context = "", 0, []
    i, n = 0, len(lines)
    while i < n:
        line = lines[i]
        f = FENCE.match(line)
        if f:
            marker, info = f.group(1), f.group(2).lower()
            closer = re.compile(r"^\s{0,3}%s{%d,}\s*$" % (re.escape(marker[0]), len(marker)))
            j = i + 1
            while j < n and not closer.match(lines[j]):
                j += 1
            if info == "deck":
                yield heading, heading_line, context, i + 1, "\n".join(lines[i + 1:j])
            i = j + 1
            continue
        h = HEADING.match(line)
        if h:
            heading, heading_line, context = h.group(2), i + 1, []
        else:
            context.append(line)
        i += 1


def _title_from(context):
    for line in context:
        m = TITLE_LINE.match(line)
        if m:
            return m.group(1).strip()
    return ""


def _near(word, options):
    m = difflib.get_close_matches(str(word), list(options), n=1)
    return " (did you mean '%s'?)" % m[0] if m else ""


def parse(path):
    """Parse an outline file into a DeckSpec, its `deck:` settings merged over the project's
    frame profile (deck.config.yaml, frame_profile.py)."""
    from deckwright import frame_profile
    deck = parse_text(Path(path).read_text(encoding="utf-8"), str(path))
    deck.settings, errs, note = frame_profile.apply(deck.settings, path, DECK_KEYS)
    for e in errs:
        deck.issues.append(Issue("error", 1, "deck settings", e))
    deck.profile_note = note
    return deck


def parse_text(text, name="<outline>"):
    """Parse outline text into a DeckSpec. Structural problems become issues; nothing raises."""
    deck = DeckSpec(name)
    seen_ids, ordinal = {}, 0

    def issue(level, line, where, msg):
        deck.issues.append(Issue(level, line, where, msg))

    for heading, hline, context, bline, body in _blocks(text.splitlines()):
        try:
            data = yaml.safe_load(body) or {}
        except yaml.YAMLError as e:
            mark = getattr(e, "problem_mark", None)
            at = bline + 1 + (mark.line if mark else 0)
            issue("error", at, heading or "deck block", "YAML: %s" % (getattr(e, "problem", None) or e))
            continue
        if not isinstance(data, dict):
            issue("error", bline, heading or "deck block", "the deck block must be a mapping of keys")
            continue

        if "deck" in data:
            if deck.settings:
                issue("error", bline, "deck settings", "a second `deck:` settings block")
            settings = data["deck"] or {}
            if not isinstance(settings, dict):
                issue("error", bline, "deck settings", "`deck:` must be a mapping")
                continue
            for k in settings:
                if k not in DECK_KEYS:
                    issue("error", bline, "deck settings", "unknown key '%s'%s" % (k, _near(k, DECK_KEYS)))
            deck.settings = settings
            continue

        ordinal += 1
        m = SLIDE_ID.match(heading)
        sid = str(data.get("id") or (m.group(1).upper() if m else "slide %d" % ordinal))
        if sid in seen_ids:
            issue("error", bline, sid, "slide id also used at line %d" % seen_ids[sid])
        seen_ids.setdefault(sid, bline)

        s = SlideSpec(id=sid, heading=heading, line=bline)
        s.title = str(data.get("title") or _title_from(context)).strip()
        s.section = str(data.get("section") or "").strip()
        s.notes = str(data.get("notes") or "")
        s.template_layout = str(data.get("template_layout") or "").strip()
        s.unapproved = str(data.get("unapproved") or "").strip()
        src = data.get("sources") or []
        s.sources = [str(x) for x in (src if isinstance(src, list) else [src])]
        try:
            s.layout = parse_layout(data.get("layout", "full"))
        except ValueError as e:
            # keep validating the regions that are there, so one fix pass sees every error
            issue("error", bline, sid, str(e))
            s.layout = Layout("invalid", [k for k, v in data.items()
                                          if k not in SLIDE_KEYS and isinstance(v, dict)])

        if s.layout.kind == "full" and "component" in data and "body" not in data:
            # shorthand: a one-region slide may put its component at the top level
            data = {**{k: v for k, v in data.items() if k in SLIDE_KEYS},
                    "body": {k: v for k, v in data.items() if k not in SLIDE_KEYS}}
        for k, v in data.items():
            if k in SLIDE_KEYS:
                continue
            if k not in s.layout.regions:
                issue("error", bline, sid, "'%s' is not a region of layout %s (regions: %s)%s"
                      % (k, s.layout.kind, ", ".join(s.layout.regions), _near(k, s.layout.regions + list(SLIDE_KEYS))))
                continue
            if not isinstance(v, dict) or not v.get("component"):
                issue("error", bline, "%s %s" % (sid, k), "a region needs `component:` and its inputs")
                continue
            inputs = {kk: vv for kk, vv in v.items() if kk != "component"}
            s.regions.append(Region(k, str(v["component"]), inputs))
        deck.slides.append(s)
    return deck


PLACEHOLDER = re.compile(r"\[(?:justification|tbc|tbd|todo|placeholder|insert[^\]]*|source|text|xx+)\]|\bTBC\b|\bTBD\b|lorem ipsum",
                         re.I)


def _placeholders(value):
    """Placeholder strings ("[Justification]", "TBC") anywhere in a region's inputs."""
    if isinstance(value, dict):
        return sorted({p for v in value.values() for p in _placeholders(v)})
    if isinstance(value, list):
        return sorted({p for v in value for p in _placeholders(v)})
    return [m.group(0) for m in PLACEHOLDER.finditer(value)] if isinstance(value, str) else []


def _unapproved(settings, r):
    """`approved: {component: [forms] | null}` in the profile lists the elements the project
    allows; null allows any form. A form not named falls back to `component_defaults`,
    then to "default" (the component's own default form)."""
    approved = settings.get("approved")
    if not isinstance(approved, dict):
        return []
    if r.component not in approved:
        return ["'%s' is not an approved element (approved: %s)" % (r.component, ", ".join(sorted(approved)))]
    forms = approved[r.component]
    if not forms:
        return []
    d = (settings.get("component_defaults") or {}).get(r.component) or {}
    form = r.inputs.get("form") or d.get("form") or "default"
    if form not in forms:
        return ["%s form '%s' is not approved (approved: %s)" % (r.component, form, ", ".join(map(str, forms)))]
    return []


def check(deck, contract=None):
    """Validate a parsed DeckSpec in place; returns deck.issues. `contract` is optional."""
    def issue(level, line, where, msg):
        deck.issues.append(Issue(level, line, where, msg))

    sections = deck.sections()
    declared = bool(deck.settings.get("sections"))
    if not deck.slides:
        issue("error", 1, deck.path, "no ```deck blocks found")
    for e in furniture.check_config(deck.settings):
        issue("error", 1, "deck settings", e)
    for s in deck.slides:
        is_cover = any(r.component == "cover" for r in s.regions)
        if not s.title:
            issue("error", s.line, s.id, "no title: add `title:` or a **Headline:** line under the heading")
        elif len(s.title.split()) > TITLE_WORDS_MAX and not is_cover:
            issue("warning", s.line, s.id, "title is %d words; the ceiling is %d"
                  % (len(s.title.split()), TITLE_WORDS_MAX))
        if not s.section and not is_cover:
            issue("error", s.line, s.id, "no `section:` (one of %s, or appendix / none)"
                  % (", ".join(sections) or "the deck's sections"))
        elif declared and s.section not in sections and s.section.lower() not in SPECIAL_SECTIONS and not is_cover:
            issue("error", s.line, s.id, "section '%s' is not declared%s"
                  % (s.section, _near(s.section, sections)))

        have = {r.name for r in s.regions}
        for r in s.layout.regions:
            if r not in have:
                issue("error", s.line, s.id, "layout %s needs region '%s'" % (s.layout.kind, r))

        sourced = bool(s.sources)
        for r in s.regions:
            where = "%s %s (%s)" % (s.id, r.name, r.component)
            mod = components.get(r.component)
            if mod is None:
                issue("error", s.line, where, "unknown component%s"
                      % _near(r.component, components.REGISTRY))
                continue
            for e in mod.SCHEMA.check(r.inputs, r.component):
                issue("error", s.line, where, e)
            for e in _unapproved(deck.settings, r):
                issue("warning" if s.unapproved else "error", s.line, where,
                      e + ("; allowed by `unapproved: %s`" % s.unapproved if s.unapproved
                           else "; pick an approved element or give the slide `unapproved: <reason>`"))
            for p in _placeholders(r.inputs):
                issue("error", s.line, where, "placeholder text '%s'; write the real content" % p)
            for w in getattr(mod, "WARN", lambda v, p: [])(r.inputs, r.component):
                issue("warning", s.line, where, w)
            if getattr(mod, "NEEDS_SOURCE", False) and has_number(r.inputs) \
                    and not sourced and not has_source(r.inputs):
                issue("warning", s.line, where, "has figures but the slide has no `sources:`")
            if not components.drawable(r.component):
                issue("info", s.line, where, "not drawable yet (inputs validated; render pending)")

    if contract is not None:
        _check_against(deck, contract, sections, issue)
    return deck.issues


def _check_against(deck, contract, sections, issue):
    """Template-level checks: enough section layouts, an appendix layout if needed."""
    if deck.settings.get("furniture", "generated") == "generated":
        _check_template_layouts(deck, contract, issue)
        return
    fam = contract.section_layouts(n=len(sections))
    if not fam:
        issue("warning", 1, "template", "no section tracker on this master; slides will carry no tracker")
    else:
        cells = fam[0].tracker.cells
        have = {li.tracker.highlight for li in fam}
        missing = [i + 1 for i in range(len(sections)) if i not in have]
        if len(sections) > len(cells):
            issue("warning", 1, "template", "%d sections but the tracker has %d cells; the build "
                  "will add cells" % (len(sections), len(cells)))
        if missing:
            issue("info", 1, "template", "no layout highlights section position(s) %s; the build "
                  "will duplicate a section layout for each" % ", ".join(map(str, missing)))
    _check_template_layouts(deck, contract, issue)
    if any(s.section.lower() == "appendix" for s in deck.slides) and not contract.by_role("appendix"):
        issue("warning", 1, "template", "appendix slides but no appendix layout; the last section "
              "layout will be used with its tracker hidden")


def _check_template_layouts(deck, contract, issue):
    for s in deck.slides:
        if s.template_layout:
            try:
                contract.layout(s.template_layout)
            except KeyError:
                names = [li.name for li in contract.master.layouts]
                issue("error", s.line, s.id, "template_layout '%s' is not a layout of the template%s"
                      % (s.template_layout, _near(s.template_layout, names)))
