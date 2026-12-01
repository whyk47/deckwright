"""Tests for the deck engine. They need python-pptx only, not PowerPoint."""

from pathlib import Path

import pptx
import pytest

from deckwright import build, components, deck, spec, verify

ROOT = Path(__file__).resolve().parents[1]
DEMO = ROOT / "examples" / "demo.md"

SLIDE = """```deck
deck: {profile: false, sections: [Plan]}
```

## S1

**Headline:** Three stages narrow the list to a short set of accounts

```deck
section: Plan
%s
```
"""


def checked(tmp_path, body):
    path = tmp_path / "outline.md"
    path.write_text(SLIDE % body, encoding="utf-8")
    parsed = spec.parse(path)
    spec.check(parsed)
    return parsed


def messages(parsed):
    return " | ".join(str(i) for i in parsed.errors)


def test_registry_holds_the_documented_components():
    assert sorted(components.REGISTRY) == [
        "agenda", "cause_effect", "cycle", "funnel", "hub_spoke",
        "quote", "swimlane", "venn", "waterfall"]


def test_demo_outline_has_no_errors():
    parsed = spec.parse(DEMO)
    spec.check(parsed)
    assert parsed.errors == []
    assert len(parsed.slides) == 9


def test_check_reports_unknown_component(tmp_path):
    parsed = checked(tmp_path, "component: funel")
    assert "unknown component" in messages(parsed)
    assert "funnel" in messages(parsed)


def test_check_reports_missing_input(tmp_path):
    parsed = checked(tmp_path, "component: funnel")
    assert "stages" in messages(parsed)


def test_check_reports_undeclared_section(tmp_path):
    path = tmp_path / "outline.md"
    path.write_text(SLIDE.replace("section: Plan\n", "section: Other\n") % "component: agenda",
                    encoding="utf-8")
    parsed = spec.parse(path)
    spec.check(parsed)
    assert "is not declared" in messages(parsed)


def test_check_reports_bad_yaml():
    parsed = spec.parse_text("## S1\n\n```deck\nsection: [Plan\n```\n")
    assert "YAML" in messages(parsed)


def test_check_command_exit_status(tmp_path):
    path = tmp_path / "outline.md"
    path.write_text(SLIDE % "component: funel", encoding="utf-8")
    assert deck.main(["check", str(path)]) == 1


def test_build_refuses_an_outline_with_errors(tmp_path):
    path = tmp_path / "outline.md"
    path.write_text(SLIDE % "component: funel", encoding="utf-8")
    with pytest.raises(ValueError, match="deckwright check"):
        build.build(path, tmp_path / "out.pptx", template=ROOT / "templates" / "blank-16x9.pptx")


def test_demo_builds_and_verifies_without_office(tmp_path):
    out = tmp_path / "demo.pptx"
    report, _ = build.build(DEMO, out)
    assert report.issue_count == 0
    assert len(pptx.Presentation(str(out)).slides) == 9
    assert Path(str(out) + ".build.json").exists()
    fails = [str(f) for f in verify.check(out, com=False) if f.level == "FAIL"]
    assert fails == []
    assert deck.main(["verify", str(out), "--no-com"]) == 0


def profile_project(tmp_path, outline_settings):
    (tmp_path / "deck.config.yaml").write_text(
        "default: house\n"
        "profiles:\n"
        "  house:\n"
        "    template: frames/house.pptx\n"
        "    settings: {title_size: 20}\n"
        "  other:\n"
        "    settings: {title_size: 24}\n", encoding="utf-8")
    folder = tmp_path / "talk"
    folder.mkdir()
    path = folder / "outline.md"
    path.write_text("```deck\ndeck: %s\n```\n" % outline_settings, encoding="utf-8")
    return spec.parse(path)


def test_default_profile_applies_from_a_parent_folder(tmp_path):
    parsed = profile_project(tmp_path, "{sections: [Plan]}")
    assert parsed.settings["profile"] == "house"
    assert parsed.settings["title_size"] == 20
    assert Path(parsed.settings["template"]) == (tmp_path / "frames" / "house.pptx").resolve()


def test_outline_settings_win_over_the_profile(tmp_path):
    parsed = profile_project(tmp_path, "{title_size: 16}")
    assert parsed.settings["title_size"] == 16


def test_outline_picks_another_profile(tmp_path):
    parsed = profile_project(tmp_path, "{profile: other}")
    assert parsed.settings["title_size"] == 24


def test_profile_false_ignores_the_config(tmp_path):
    parsed = profile_project(tmp_path, "{profile: false}")
    assert "title_size" not in parsed.settings


def test_unknown_profile_is_an_error(tmp_path):
    parsed = profile_project(tmp_path, "{profile: missing}")
    assert "is not in" in messages(parsed)
