"""
frame_profile.py - a project's frame profiles, read from `deck.config.yaml`.

The build looks for `deck.config.yaml` in the outline's folder and then in each parent
folder. The first one found is the project config:

    default: house                      # the profile an outline gets when it names none
    profiles:
      house:
        template: templates/house.pptx          # relative to this file
        settings: {title_size: 18}              # any `deck:` key
      other:
        template: ...

A profile gives `template`, `logo` (paths relative to the config file) and `settings`.
The outline's own `deck:` keys win over the profile's. `deck: profile: other` picks
another profile; `profile: false` ignores the config. An outline that names its own
`template:` and no `profile:` gets no profile, so one template's frame never leaks onto another.
"""

from pathlib import Path

import yaml

CONFIG_NAME = "deck.config.yaml"
PATH_KEYS = ("template", "logo")


def find(start):
    """The nearest deck.config.yaml at or above `start`, or None."""
    d = Path(start).resolve()
    for p in [d] + list(d.parents):
        c = p / CONFIG_NAME
        if c.is_file():
            return c
    return None


def apply(settings, outline, known_keys):
    """Merge the chosen profile under the outline's `deck:` settings.
    -> (merged settings, [error messages], note or None)."""
    if settings.get("profile") is False:
        return settings, [], None
    if settings.get("template") and not settings.get("profile"):
        return settings, [], None       # an outline naming its own template opts out of the default
    cfg_path = find(Path(outline).parent)
    if cfg_path is None:
        if settings.get("profile"):
            return settings, ["profile: no %s at or above the outline" % CONFIG_NAME], None
        return settings, [], None
    try:
        cfg = yaml.safe_load(cfg_path.read_text(encoding="utf-8")) or {}
    except yaml.YAMLError as e:
        return settings, ["%s: %s" % (cfg_path, e)], None
    profiles = cfg.get("profiles") or {}
    name = settings.get("profile") or cfg.get("default")
    if not name:
        return settings, [], None
    if name not in profiles:
        return settings, ["profile: '%s' is not in %s (have: %s)"
                          % (name, cfg_path, ", ".join(profiles) or "none")], None
    prof = profiles[name] or {}
    base = cfg_path.parent
    merged = dict(prof.get("settings") or {})
    for k in PATH_KEYS:
        if k in prof:
            merged[k] = prof[k]
    errs = ["profile %s: unknown key '%s'" % (name, k) for k in merged if k not in known_keys]
    for k in PATH_KEYS:
        v = merged.get(k)
        if isinstance(v, str) and not Path(v).is_absolute():
            merged[k] = str((base / v).resolve())
    # the outline wins; its relative paths stay relative to the outline
    merged.update(settings)
    merged["profile"] = name
    return merged, errs, "profile %s from %s" % (name, cfg_path)
