"""
icons.py - which local file an icon name means. Nothing is downloaded.

prims.icon looks a name up in this order:

  1. a file (as given, or relative to the outline)
  2. the deck's `deck: icons:` folders
  3. your icon folder, ~/.deckwright/icons/<slug>.png (an optional credits.json beside
     it maps a search phrase to a file)

When nothing matches, prims.icon draws a lettered disc and records an issue.

`search_term(label)` turns a free-text label ("Cold-chain gaps", "Rising fuel cost") into
one or two concrete words ("cold chain", "fuel cost").
"""

import json
import re
from pathlib import Path

CACHE = Path.home() / ".deckwright" / "icons"   # optional user icon folder


def slug(text, n=40):
    s = re.sub(r"[^a-z0-9]+", "-", str(text).lower()).strip("-")
    return s[:n].rstrip("-") or "icon"


# ---------------------------------------------------------------- label -> search term
STOP = set("""
a an the and or of for to in on at by with from into over under per vs via as is are be
our their its your my we they it this that these those new more less most least very
do does did has had have was were been can will would should may might must
""".split())
# qualifiers and abstractions: they say how much or which way, not what to draw
VAGUE = set("""
rising falling growing declining increasing decreasing higher lower high low rise fall
increase decrease growth decline gap gaps lack lacking poor weak strong better worse best
key main core major minor big small large limited missing low-cost cost-effective
improved improving reduced reducing cut cuts boost boosting drive driving issue issues
problem problems challenge challenges risk risks need needs level levels rate rates
total overall current future potential better-than share
""".split())
# words whose final s is not a plural
KEEP_S = {"logistics", "news", "glass", "gas", "bus", "analytics", "sales", "series",
          "process", "business", "access", "chassis", "status", "campus", "virus", "census",
          "diabetes", "species", "means", "lens", "canvas", "atlas", "bias", "corps",
          "headquarters", "scissors", "trousers", "glasses", "economics", "rabies", "herpes",
          "measles", "mumps", "physics", "mathematics", "statistics", "ethics", "politics",
          "electronics", "robotics", "genetics", "athletics", "aerobics", "metrics", "lyrics"}
# a word alone is never a query: it draws nothing ("so what" fell back to "so")
NOISE = {"so", "no", "not", "what", "p", "yes", "ok", "vs", "via", "etc", "eg", "ie", "out",
         "off", "up", "down", "too", "also", "just", "only"}
# short words that are still worth a search (everything else needs 3+ letters)
ACRONYMS = {"ai", "it", "hr", "ux", "ui", "vr", "ar", "ev", "gp", "er", "pc", "tv", "iot",
            "api", "kpi", "roi", "esg", "crm", "erp", "auc", "bmi", "icu", "atm", "gps"}
MIN_LETTERS = 3
MAX_QUERIES = 10
# "p-value" stays whole and "cold-chain" splits; letters then digits stay one token
_TOKEN = re.compile(r"[A-Za-z]{1,2}-[A-Za-z]+|[A-Za-z]+[0-9]+[A-Za-z]*|[A-Za-z]+")


def _singular(w):
    if (w in KEEP_S or w in PROPER or w in ACRONYMS or len(w) <= 3 or "-" in w
            or any(c.isdigit() for c in w) or w.endswith(("ss", "us", "is", "ics"))):
        return w
    if w.endswith("ies") and len(w) > 4:
        return w[:-3] + "y"
    if w.endswith(("sses", "ches", "shes", "xes", "zzes")):     # misses -> miss, boxes -> box
        return w[:-2]
    if w.endswith("s"):
        return w[:-1]
    return w


def _tokens(text):
    """Lower-case word tokens. A token written in capitals (NASA) is an acronym and is
    marked with a leading '=' so it is never singularised; see _word."""
    out = []
    for t in _TOKEN.findall(re.sub(r"\*\*|__|`", "", str(text or ""))):
        out.append(("=" if len(t) > 2 and t.isupper() else "") + t.lower())
    return out


def _word(t):
    """A token's search form: acronyms as written, other words singular."""
    return t[1:] if t.startswith("=") else _singular(t)


def query_ok(q):
    """A search phrase worth trying: 3+ letters (or a known acronym) and not a lone noise word."""
    q = " ".join(str(q or "").split()).lower()
    letters = re.sub(r"[^a-z]", "", q)
    if not q or q in NOISE:
        return False
    return len(letters) >= MIN_LETTERS or q in ACRONYMS


def search_term(label, max_words=2):
    """The 1-2 most concrete words of a free-text label, as an icon search term.

    Drops markup, numbers, stopwords and qualifiers ("rising", "gaps"), singularises plain
    plurals and keeps the first `max_words` words left in the label's order:
    "Cold-chain gaps" -> "cold chain", "Rising fuel cost" -> "fuel cost",
    "3 new warehouses in Leeds" -> "warehouse leeds". When everything is filtered out it
    falls back to a word's concrete stand-in ("p = 0.007" -> "statistics", "8.1 vs 4.3" ->
    "comparison"), then to the label's first word if that is a usable query, and to "" when
    nothing is ("p", "so" and "no" are never search terms)."""
    toks = _tokens(label)
    words = [t.lstrip("=") for t in toks]
    keep = [_word(t) for t, w in zip(toks, words) if w not in STOP and w not in VAGUE and len(w) > 1]
    if not keep:
        for w in words:
            if w in PROPER:
                return PROPER[w]
        keep = [w for w in words if w not in STOP and query_ok(w)][:1]
    return " ".join(keep[:max_words])


# abstract words with no obvious picture -> a concrete stand-in to try after the words fail
STAND_IN = {"why": "question", "now": "clock", "time": "clock", "when": "calendar",
            "us": "team", "who": "people", "how": "gear", "what": "idea", "money": "coins",
            "cost": "coins", "price": "price tag", "saving": "piggy bank", "revenue": "growth",
            "profit": "growth", "speed": "speedometer", "quality": "quality", "trust": "handshake",
            "partner": "handshake", "customer": "customer", "market": "market", "demand": "chart",
            "regulation": "law", "policy": "document", "compliance": "checklist",
            "so what": "lightbulb", "today": "calendar", "meaning": "lightbulb",
            "worst case": "warning", "assumed": "thinking", "assumption": "thinking",
            "estimate": "calculator", "appointment": "calendar", "memorising": "brain",
            "memorizing": "brain", "tested": "test tube", "yield": "target"}
# acronyms and symbols -> the concept they stand for
PROPER = {"auc": "chart", "p-value": "statistics", "p": "statistics", "vs": "comparison",
          "versus": "comparison"}


def query_variants(term, cap=MAX_QUERIES):
    """Names to look up for `term`, most specific first: the term, its two-word search
    term, hand-written stand-ins, then single words with the head noun first. No name is
    under 3 letters (bar a known acronym) or a lone noise word."""
    term = " ".join(str(term or "").strip().lower().split())
    words = [_word(t) for t in _tokens(term) if t.lstrip("=") not in STOP and len(t.lstrip("=")) > 1]
    head = words[::-1]                                  # the head noun usually ends the phrase
    out = []

    def add(q):
        q = " ".join(str(q or "").split())
        if query_ok(q) and q not in out:
            out.append(q)

    two = search_term(term, 2)
    add(term)
    add(two)
    for w in [term, two, search_term(term, 1)] + head:
        for table in (STAND_IN, PROPER):
            if w in table:
                add(table[w])
    for w in head:
        if w not in STAND_IN and w not in VAGUE:
            add(w)
    return out[:cap]


# ---------------------------------------------------------------- cache
def _credits(folder):
    path = Path(folder) / "credits.json"
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return []


def cached(name, cache=CACHE):
    """The icon file for `name` in `cache` (by slug, or by a query recorded in credits.json)."""
    if not cache or not str(name).strip():
        return None
    cache = Path(cache)
    for ext in (".png", ".jpg"):
        p = cache / (slug(name) + ext)
        if p.is_file():
            return p
    key = str(name).strip().lower()
    for e in _credits(cache):
        if str(e.get("query", "")).strip().lower() == key:
            p = cache / str(e.get("file", ""))
            if p.is_file():
                return p
    return None
