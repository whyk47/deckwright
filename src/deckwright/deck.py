"""
deckwright - slide outline in, finished deck out.

  deckwright contract TEMPLATE [--json] [--master N]   what the template allows (guides, palette, tracker)
  deckwright check OUTLINE [--template T] [--strict]   validate every ```deck block before drawing
  deckwright build OUTLINE -o OUT.pptx [--template T]  draw the deck (writes OUT.pptx.build.json)
  deckwright verify DECK.pptx [--no-com]               deterministic checks; exit 1 on a FAIL
  deckwright render DECK.pptx [--out DIR] [--slides 1,3-5]  PNG per slide via PowerPoint + contact sheet
  deckwright components [NAME]                         the component catalogue and each one's inputs
Exit status: 0 clean, 1 errors (or warnings under --strict), 2 usage.
"""

import argparse
import json
import sys
from pathlib import Path

from deckwright import build as build_mod    # noqa: E402
from deckwright import components            # noqa: E402
from deckwright import contract as contract_mod   # noqa: E402
from deckwright import spec                  # noqa: E402
from deckwright.schema import describe  # noqa: E402


def ascii_out(text):
    print(str(text).encode("ascii", "replace").decode("ascii"))


def find_template(deck, outline, given):
    t = given or deck.settings.get("template")
    if not t:
        return None
    for base in (Path(outline).parent, Path.cwd()):
        p = (base / t) if not Path(t).is_absolute() else Path(t)
        if p.exists():
            return p
    raise FileNotFoundError("template not found: %s" % t)


def cmd_check(a):
    deck = spec.parse(a.outline)
    c = None
    try:
        tpath = find_template(deck, a.outline, a.template)
        if tpath:
            c = contract_mod.read_contract(tpath, deck.settings.get("master"))
    except FileNotFoundError as e:
        deck.issues.append(spec.Issue("error", 1, "template", str(e)))
    spec.check(deck, c)

    if a.json:
        print(json.dumps({
            "slides": [{"id": s.id, "title": s.title, "section": s.section, "layout": s.layout.kind,
                        "regions": {r.name: r.component for r in s.regions}} for s in deck.slides],
            "sections": deck.sections(),
            "issues": [vars(i) for i in deck.issues],
        }, indent=2, default=str))
    else:
        shown = [i for i in deck.issues if a.verbose or i.level != "info"]
        for i in sorted(shown, key=lambda i: (i.line, i.level)):
            ascii_out(i)
        pending = sorted({r.component for s in deck.slides for r in s.regions
                          if components.get(r.component) and not components.drawable(r.component)})
        ascii_out("%d slides, sections: %s" % (len(deck.slides), " | ".join(deck.sections()) or "-"))
        if c is not None:
            fam = c.section_layouts(n=len(deck.sections()))
            ascii_out("template: %s (tracker: %s)" % (Path(c.path).name,
                      " | ".join(fam[0].tracker.cells) if fam else "none"))
        if pending:
            ascii_out("render pending for: %s" % ", ".join(pending))
        ascii_out("%d errors, %d warnings" % (len(deck.errors), len(deck.warnings)))
    fail = deck.errors or (a.strict and deck.warnings)
    return 1 if fail else 0


def cmd_build(a):
    try:
        report, deck = build_mod.build(a.outline, a.output, a.template, a.master)
    except (ValueError, FileNotFoundError) as e:
        ascii_out("BUILD REFUSED: %s" % e)
        return 1
    for n in report.layout_notes:
        ascii_out("layout: %s" % n)
    for s in report.slides:
        for i in s.issues:
            ascii_out("ISSUE %s" % i)
    ascii_out("built %d slides -> %s (tracker: %s); %d drawing issues"
              % (len(report.slides), a.output, " | ".join(report.tracker) or "none", report.issue_count))
    return 0


def cmd_components(a):
    names = [a.name] if a.name else sorted(components.REGISTRY)
    for n in names:
        mod = components.get(n)
        if mod is None:
            ascii_out("unknown component: %s" % n)
            return 1
        state = "drawable" if components.drawable(n) else "inputs only"
        ascii_out("%-14s %s  [%s]" % (n, mod.SUMMARY, state))
        if a.name or a.verbose:
            for line in describe(mod.SCHEMA, "    "):
                ascii_out(line)
    return 0


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.strip().splitlines()[0])
    sub = ap.add_subparsers(dest="cmd", required=True)

    p = sub.add_parser("contract", help="read a template's contract")
    p.add_argument("rest", nargs=argparse.REMAINDER)

    p = sub.add_parser("check", help="validate an outline's deck blocks")
    p.add_argument("outline")
    p.add_argument("--template", help="overrides the outline's deck: template")
    p.add_argument("--strict", action="store_true", help="warnings fail too")
    p.add_argument("--json", action="store_true")
    p.add_argument("-v", "--verbose", action="store_true", help="also list info lines")

    p = sub.add_parser("build", help="draw the deck from an outline")
    p.add_argument("outline")
    p.add_argument("-o", "--output", required=True)
    p.add_argument("--template", help="overrides the outline's deck: template")
    p.add_argument("--master", type=int)

    p = sub.add_parser("verify", help="deterministic checks on a built deck")
    p.add_argument("rest", nargs=argparse.REMAINDER)

    p = sub.add_parser("render", help="export slides to PNG via PowerPoint")
    p.add_argument("rest", nargs=argparse.REMAINDER)

    p = sub.add_parser("components", help="list components and their inputs")
    p.add_argument("name", nargs="?")
    p.add_argument("-v", "--verbose", action="store_true")

    a = ap.parse_args(argv)
    if a.cmd == "contract":
        return contract_mod.main(a.rest)
    if a.cmd == "check":
        return cmd_check(a)
    if a.cmd == "build":
        return cmd_build(a)
    if a.cmd == "verify":
        from deckwright import verify
        return verify.main(a.rest)
    if a.cmd == "render":
        from deckwright import render
        return render.main(a.rest)
    return cmd_components(a)


if __name__ == "__main__":
    sys.exit(main())
