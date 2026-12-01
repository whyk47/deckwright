"""
schema.py - the small type language every component uses to declare its inputs.

A component's SCHEMA is an Obj. validate(value, schema, path) returns a list of
error strings, each naming the input path ("stages[2].value"), so `deckwright check`
can point at the exact missing or malformed input before anything is drawn.

Every Obj also accepts an optional `source` key: any numeric input may carry its
own citation, which verify.py later folds into the slide's sources line.
"""

import datetime
import re
import difflib
import numbers


class Field:
    doc = "any"

    def check(self, value, path):
        return []


class Any(Field):
    doc = "any"


class Str(Field):
    doc = "text"

    def __init__(self, choices=None, max_words=None, numbers=True):
        self.choices = tuple(choices) if choices else None
        self.max_words = max_words
        self.numbers = numbers      # False: a bare number is not text (e.g. an out-of-range score)
        if self.choices:
            self.doc = " | ".join(self.choices)

    def check(self, value, path):
        ok = (str, numbers.Number) if self.numbers else (str,)
        if isinstance(value, bool) or not isinstance(value, ok):
            return ["%s: expected text, got %r" % (path, value)]
        text = str(value)
        if self.choices and text not in self.choices:
            return ["%s: '%s' is not one of %s" % (path, text, ", ".join(self.choices))]
        if self.max_words and len(text.split()) > self.max_words:
            return ["%s: %d words, limit %d" % (path, len(text.split()), self.max_words)]
        return []


class Num(Field):
    """A number. `lo`/`hi` bound it inclusively; `integer` forbids fractions."""
    doc = "number"

    def __init__(self, lo=None, hi=None, integer=False):
        self.lo, self.hi, self.integer = lo, hi, integer
        if integer:
            self.doc = "integer"
        if lo is not None and hi is not None:
            self.doc += " %s-%s" % (lo, hi)

    def check(self, value, path):
        if isinstance(value, bool) or not isinstance(value, numbers.Number):
            return ["%s: expected a number, got %r" % (path, value)]
        if self.integer and value != int(value):
            return ["%s: expected a whole number, got %r" % (path, value)]
        if self.lo is not None and value < self.lo:
            return ["%s: %r is below %r" % (path, value, self.lo)]
        if self.hi is not None and value > self.hi:
            return ["%s: %r is above %r" % (path, value, self.hi)]
        return []


MONTHS = {m: i for i, m in enumerate(
    ("jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"), 1)}


def _month_end(y, m):
    nxt = datetime.date(y + (m == 12), m % 12 + 1, 1)
    return nxt - datetime.timedelta(days=1)


def parse_period(value):
    """A date or period -> (first day, last day), or None if it cannot be read.

    Accepts a date (YAML reads 2027-03-01 as one), a year (2027), "2027-03",
    "Q1 2027" / "2027 Q1" / "Q1'27", "H2 2028", "Mar 2027" / "March 2027"."""
    if isinstance(value, bool):
        return None
    if isinstance(value, datetime.datetime):
        value = value.date()
    if isinstance(value, datetime.date):
        return value, value
    if isinstance(value, numbers.Number):
        y = int(value)
        return (datetime.date(y, 1, 1), datetime.date(y, 12, 31)) if 1900 < y < 2200 else None
    s = str(value).strip().lower().replace("'", " 20")
    m = re.fullmatch(r"(\d{4})", s)
    if m:
        return parse_period(int(m.group(1)))
    m = re.fullmatch(r"(\d{4})-(\d{1,2})(?:-(\d{1,2}))?", s)
    try:
        if m:
            y, mo = int(m.group(1)), int(m.group(2))
            if m.group(3):
                d = datetime.date(y, mo, int(m.group(3)))
                return d, d
            return datetime.date(y, mo, 1), _month_end(y, mo)
        m = re.fullmatch(r"([qh])([1-4])\s*(\d{4})|(\d{4})\s*([qh])([1-4])", s)
        if m:
            kind, n, y = (m.group(1), m.group(2), m.group(3)) if m.group(1) else \
                         (m.group(5), m.group(6), m.group(4))
            n, y = int(n), int(y)
            span = 3 if kind == "q" else 6
            if n > 12 // span:
                return None
            first = (n - 1) * span + 1
            return datetime.date(y, first, 1), _month_end(y, first + span - 1)
        m = re.fullmatch(r"([a-z]+)\.?\s*(\d{4})", s)
        if m and m.group(1)[:3] in MONTHS:
            mo, y = MONTHS[m.group(1)[:3]], int(m.group(2))
            return datetime.date(y, mo, 1), _month_end(y, mo)
    except ValueError:
        return None
    return None


class Date(Field):
    """A date or period: 2027-03-01 (YAML reads it as a date), "Q1 2027", "Mar 2027", 2027."""
    doc = "date or period"

    def check(self, value, path):
        if parse_period(value) is None:
            return ["%s: %r is not a date or period (use 2027-03-31, Mar 2027, Q1 2027, "
                    "H2 2027 or 2027)" % (path, value)]
        return []


class Bool(Field):
    doc = "true | false"

    def check(self, value, path):
        return [] if isinstance(value, bool) else ["%s: expected true or false" % path]


class OneOf(Field):
    """Accept the first alternative that validates cleanly."""

    def __init__(self, *options):
        self.options = options
        self.doc = " or ".join(o.doc for o in options)

    def check(self, value, path):
        errs = []
        for opt in self.options:
            e = opt.check(value, path)
            if not e:
                return []
            errs.append(e)
        # Only one alternative takes this kind of value (text vs a mapping): its own
        # message ("30 words, limit 25") says more than the list of alternatives.
        right_kind = [e for e in errs if not (len(e) == 1 and e[0].startswith(path + ": expected"))]
        if len(right_kind) == 1:
            return right_kind[0]
        return ["%s: expected %s, got %r" % (path, self.doc, value)]


class List(Field):
    def __init__(self, item, lo=None, hi=None):
        self.item, self.lo, self.hi = item, lo, hi
        span = ""
        if lo is not None or hi is not None:
            span = " [%s-%s]" % (lo if lo is not None else 0, hi if hi is not None else "n")
        self.doc = "list of %s%s" % (item.doc, span)

    def check(self, value, path):
        if not isinstance(value, list):
            return ["%s: expected a list, got %s" % (path, type(value).__name__)]
        errs = []
        if self.lo is not None and len(value) < self.lo:
            errs.append("%s: %d items, needs at least %d" % (path, len(value), self.lo))
        if self.hi is not None and len(value) > self.hi:
            errs.append("%s: %d items, allows at most %d" % (path, len(value), self.hi))
        for i, v in enumerate(value):
            errs += self.item.check(v, "%s[%d]" % (path, i))
        return errs


class Map(Field):
    """A mapping with free keys (e.g. scenarios keyed by name)."""

    def __init__(self, value, lo=None):
        self.value, self.lo = value, lo
        self.doc = "map of name -> %s" % value.doc

    def check(self, value, path):
        if not isinstance(value, dict):
            return ["%s: expected a mapping, got %s" % (path, type(value).__name__)]
        errs = []
        if self.lo is not None and len(value) < self.lo:
            errs.append("%s: %d entries, needs at least %d" % (path, len(value), self.lo))
        for k, v in value.items():
            errs += self.value.check(v, "%s.%s" % (path, k))
        return errs


class Obj(Field):
    """A mapping with named keys. Unknown keys are errors (they are usually typos)."""

    def __init__(self, required=None, optional=None, rule=None):
        self.required = dict(required or {})
        self.optional = dict(optional or {})
        self.optional.setdefault("source", Str())
        self.rule = rule            # rule(value, path) -> errors, for cross-field checks
        self.doc = "{%s}" % ", ".join(self.required)

    def keys(self):
        return list(self.required) + list(self.optional)

    def check(self, value, path):
        if not isinstance(value, dict):
            return ["%s: expected a mapping {...}, got %s" % (path, type(value).__name__)]
        errs = []
        for k, f in self.required.items():
            if k not in value or value[k] is None:
                errs.append("%s: missing required input '%s' (%s)" % (path, k, f.doc))
            else:
                errs += f.check(value[k], "%s.%s" % (path, k))
        for k, v in value.items():
            if k in self.required:
                continue
            if k in self.optional:
                if v is not None:
                    errs += self.optional[k].check(v, "%s.%s" % (path, k))
                continue
            near = difflib.get_close_matches(str(k), self.keys(), n=1)
            hint = " (did you mean '%s'?)" % near[0] if near else ""
            errs.append("%s: unknown input '%s'%s" % (path, k, hint))
        if not errs and self.rule:
            errs += self.rule(value, path)
        return errs


def validate(value, schema, path):
    return schema.check(value, path)


def describe(schema, indent="  "):
    """Plain-text listing of an Obj's inputs, for `deckwright components`."""
    lines = []
    for k, f in schema.required.items():
        lines.append("%s%s: %s" % (indent, k, f.doc))
    for k, f in schema.optional.items():
        if k != "source":
            lines.append("%s%s (optional): %s" % (indent, k, f.doc))
    return lines


def has_number(value):
    """True if any leaf of a nested input is a number (so the slide needs a source)."""
    if isinstance(value, bool):
        return False
    if isinstance(value, numbers.Number):
        return True
    if isinstance(value, dict):
        return any(has_number(v) for k, v in value.items() if k != "source")
    if isinstance(value, list):
        return any(has_number(v) for v in value)
    return False


def has_source(value):
    if isinstance(value, dict):
        return bool(value.get("source")) or any(has_source(v) for v in value.values())
    if isinstance(value, list):
        return any(has_source(v) for v in value)
    return False
