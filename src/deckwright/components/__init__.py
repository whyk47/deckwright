"""
components - one module per slide component.

Each module exports:
  SCHEMA        an schema.Obj naming the inputs the outline must provide
  NEEDS_SOURCE  True if its numbers are facts that need a sources line
  SUMMARY       one line for the catalogue
  render        render(ctx, box, inputs) -> list of issues, or None until the
                component is built (check still validates its inputs)

REGISTRY maps the module name (the `component:` value in the outline) to the module.
"""

import importlib
import pkgutil
from pathlib import Path

HERE = Path(__file__).resolve().parent

REGISTRY = {}

for _m in pkgutil.iter_modules([str(HERE)]):
    if _m.name.startswith("_"):
        continue
    REGISTRY[_m.name] = importlib.import_module("%s.%s" % (__name__, _m.name))


def get(name):
    return REGISTRY.get(name)


def drawable(name):
    mod = REGISTRY.get(name)
    return bool(mod and getattr(mod, "render", None))
