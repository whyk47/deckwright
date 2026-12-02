# deckwright

**Write a slide outline in Markdown. Get a native, editable PowerPoint deck. Then co-edit it with other people in PowerPoint.**

[![CI](https://github.com/whyk47/deckwright/actions/workflows/ci.yml/badge.svg)](https://github.com/whyk47/deckwright/actions/workflows/ci.yml)
![Python 3.10+](https://img.shields.io/badge/python-3.10%2B-blue)
[![Licence: MIT](https://img.shields.io/badge/licence-MIT-green)](LICENSE)

![Contact sheet of the nine demo slides: agenda, waterfall, funnel, cycle, hub and spoke, cause and effect, Venn, swimlane and quote](docs/images/sheet.png)

*The demo deck, built from [`examples/demo.md`](examples/demo.md) and rendered with PowerPoint. All data is invented.*

## Showcase

Slides from a case-competition deck (CBS Global 2026, ROCKWOOL case) made with this workflow: native shapes, tables and think-cell-compatible elements, all editable in PowerPoint.

![Title slide: Every Order Set in Stone](docs/images/showcase-title.jpg)

| | |
| --- | --- |
| ![Context slide with strengths, threats and a growth gap](docs/images/showcase-context.png) | ![Insight slide: how each buyer judges insulation and where competitors sit](docs/images/showcase-insight.png) |
| ![Recommendation slide: performance advisory with a protection terms table](docs/images/showcase-recommendation.png) | ![Rollout slide: four-year timeline, go or no-go gates and a risk matrix](docs/images/showcase-rollout.png) |

## Why

Slides drawn by hand are slow to change and hard to compare in version control. Slides exported as pictures cannot be edited.

deckwright keeps the content in a text file. It draws each slide with PowerPoint shapes and text boxes, so another person can edit the result. A PowerPoint add-on, NUT Buddy, lets several people and agents edit the same deck at the same time.

## Features

**Deck engine** (`deckwright`)

- One fenced `deck` block of YAML per slide, inside an ordinary Markdown file.
- `check` reports errors with the line, slide, region and input before anything is drawn.
- `build` draws onto your `.pptx` template. It reads the template's palette, fonts and layouts.
- `verify` runs fixed checks, for example overlapping text, shapes outside the content area, off-palette colours and missing source lines.
- `render` exports one PNG per slide and a contact sheet through PowerPoint.
- Text is measured with font files before it is drawn.
- Frame profiles in `deck.config.yaml` hold the template and style for a folder of outlines.
- No network access. Icons come from local files only.

**Scripted edits** (`deckwright-review`)

- Finds comments in Word, PowerPoint and Excel files, and filters on a mention such as `@bot`.
- Makes a small edit in place.
- For a major edit, keeps the original: a new slide with the old one hidden, a new paragraph with the old one in grey, or new cells with the old ones in grey.
- Returns `conflict`, and writes nothing, when the target text has gone or its hash has changed.
- Replies in the comment thread and keeps the original comment.

deckwright does not write the edit for you. You, a script or an agent decide the new text. The tool applies it.

## Quickstart

You need Python 3.10 or later. Building and checking a deck does not need PowerPoint.

Get the source, open a terminal in the repository folder, then run:

```bash
python -m venv .venv
source .venv/bin/activate          # Windows PowerShell: .venv\Scripts\Activate.ps1
pip install -e .

deckwright check examples/demo.md
deckwright build examples/demo.md -o out/demo.pptx
deckwright verify out/demo.pptx --no-com
```

`check` reports 9 slides with 0 errors. `build` reports 0 drawing issues. `verify` ends with `PASS: 0 findings`. The count means failures. `verify` also prints `WARN` lines for shapes that hold little text.

On Windows with PowerPoint, add the extra and render the slides:

```bash
pip install -e ".[render]"
deckwright render out/demo.pptx --out out/png
deckwright verify out/demo.pptx    # also runs the PowerPoint text overflow check
```

On Linux, install the Liberation or DejaVu fonts (Debian and Ubuntu: `fonts-liberation`, `fonts-dejavu-core`). deckwright uses a similar font when the template font is missing. Text fitting is then less exact.

## Outline format

A slide is a heading, a headline and one fenced `deck` block. A block with the single top-level key `deck:` holds settings for the whole deck.

````markdown
```deck
deck:
  sections: [Revenue]
```

## S1

**Headline:** Most prospects are lost between the demo and the paid trial

```deck
section: Revenue
component: funnel
stages:
- {label: Leads, value: 4000}
- {label: Demos, value: 1600}
- {label: Trials, value: 400}
- {label: Customers, value: 240}
drop_off_at: Trials
sources:
- Invented demonstration data (2025)
```
````

The title is the block's `title:` key, or else the `**Headline:**` line.

To put more than one component on a slide, name a layout and fill its regions:

````markdown
```deck
deck:
  sections: [Revenue]
```

## S1

**Headline:** A buyer wants proof, and most prospects stop before a trial

```deck
section: Revenue
layout: left-right 60/40
left:
  component: funnel
  stages:
  - {label: Leads, value: 4000}
  - {label: Demos, value: 1600}
  - {label: Trials, value: 400}
  - {label: Customers, value: 240}
right:
  component: quote
  quote: Show us one team saving a day a week.
  who: Fictional buyer
sources:
- Invented demonstration data (2025)
```
````

| Layout | Regions |
|---|---|
| `full` | one component |
| `left-right` (optional ratio such as `40/60`) | `left`, `right` (or `a`, `b`) |
| `top-body` | a top strip and a body |
| `2x2` | four cells |
| `columns N`, `rows N` | 2 to 5 equal parts |
| `areas:` mapping | named areas in a grid, in the style of CSS `grid-template-areas` |

Add `+ banner` to a layout name for a strip across the foot. `deckwright check` names the regions that a layout expects. See the module docstring in [`spec.py`](src/deckwright/spec.py).

## Components

This repository ships nine components. `deckwright components NAME` prints every input of one component.

| Component | Draws | Required inputs |
|---|---|---|
| `agenda` | Numbered contents, as a list or tabs | `items` |
| `waterfall` | Start bar, signed steps, optional subtotals, end bar | `steps`, `end_label` |
| `funnel` | 3 to 7 narrowing stages, with the largest drop marked | `stages` |
| `cycle` | 3 to 6 stages on a loop, with an optional hub | `stages` |
| `hub_spoke` | A central actor linked to 3 to 8 others | `hub`, `spokes` |
| `cause_effect` | 2 to 4 causes that lead to one result | `terms`, `result` |
| `venn` | 2 or 3 overlapping circles | `circles` |
| `swimlane` | Lanes by steps, with linked boxes | `lanes`, `steps`, `boxes` |
| `quote` | A quotation with attribution and an optional photo | `quote`, `who` |

## Concurrent editing in PowerPoint

The deck stays editable after the build. NUT Buddy is a PowerPoint task pane that lets several editors work on one deck at once. An editor can be a person or an agent. Each one asks for a change on the selected slide, and the change is applied in place.

![PowerPoint ribbon with the NUT Buddy button highlighted](docs/images/nutbuddy-ribbon.png)

![NUT Buddy task pane showing the Connected status and a request box for the selected slide](docs/images/nutbuddy-pane.png)

Before and after of two requests made through the pane. The add-in hid the original slide and inserted the revision straight after it. Both slides stay in the deck, so a reviewer can compare and revert.

![Before and after: a made-to-order supply slide gains stakeholder cards and a cleaner flow diagram](docs/images/edit-before-after-1.png)

![Before and after: a consignment slide gains participant icons and tighter value text](docs/images/edit-before-after-2.png)

The requests behind the second pair, as the pane shows them. Each thread names the slide, the instruction and the agent's reply.

<img src="docs/images/nutbuddy-thread.png" alt="NUT Buddy pane with two threads on slide 21: make it more concise to remove overflow, and replace with compact persona cards, each with the agent's DONE reply" width="360">

- **Selection-aware.** The pane reads the selected slide, text or shape and sends it with the request.
- **Threads per file.** Requests and replies are grouped by deck, so everyone sees the same history.
- **Steer and interrupt.** Redirect a running edit, or stop it.
- **Surgical edits.** Small changes happen in place. A major rewrite adds a revised slide after the original and hides the original, so no work is lost.
- **Conflicts.** A concurrent edit by a person always wins. The agent's change is reshaped around it.

The add-in runs against a private local dispatcher, so its code is not part of this repository. This repository contains the deck engine and the review CLI below.

## Scripted edits (`deckwright-review`)

The same edit rules are available from the command line, for scripts and agents. Replies start with `[deckwright]:`.

```bash
deckwright-review scan report.pptx --mentions
deckwright-review inspect report.pptx --slide 3
deckwright-review anchor-hash report.pptx --slide 3 --find "old wording"
deckwright-review apply report.pptx --slide 3 --find "old wording" --replace "new wording" --expect-hash HASH
deckwright-review reply report.pptx --id 1 --text "Updated the wording."
```

Other commands are `find`, `open`, `progress` and `watch`. Run `deckwright-review COMMAND --help` for the options. `apply` refuses to write if the target text changed since `anchor-hash`. It works on closed `.pptx`, `.docx` and `.xlsx` files, and on open files when pywin32 and Office are present. Work on a copy until you trust it.

## Architecture

```mermaid
flowchart LR
    subgraph engine [deckwright]
        O[outline.md] --> S[spec: parse and check]
        C[deck.config.yaml] --> P[frame_profile] --> S
        T[template.pptx] --> K[contract: palette, fonts, layouts]
        S --> B[build]
        K --> B
        B --> M[master, regions, furniture]
        M --> X[components]
        X --> H[prims, textfit, icons, style]
        H --> OUT[deck.pptx and build.json]
        OUT --> V[verify]
        OUT --> RN[render]
        V -. optional COM .-> PPT[PowerPoint]
        RN -- COM --> PPT
    end
    subgraph review [deckwright-review]
        F[Word, PowerPoint, Excel files] <--> CLI[review/cli.py]
        CLI -- OpenXML libraries --> F
        CLI -. optional COM .-> OFF[Office applications]
    end
```

The two tools share one package. They do not depend on each other at run time.

## Configuration

### Frame profiles

deckwright looks for `deck.config.yaml` in the outline's folder, then in each parent folder.

```yaml
default: house
profiles:
  house:
    template: templates/house.pptx   # relative to this file
    settings:
      title_size: 18
```

- Keys in the outline's `deck:` block override the profile.
- `deck: {profile: NAME}` chooses another profile.
- `deck: {profile: false}` ignores the file.
- An outline that names its own `template` and no profile also ignores the file.

The [`deck.config.yaml`](deck.config.yaml) in this repository is a plain placeholder that uses [`templates/blank-16x9.pptx`](templates/blank-16x9.pptx). To create that template again, run `python examples/make_template.py`. Use your own template for real work, and run `deckwright contract TEMPLATE` to see what deckwright reads from it.

### Icons

An icon name resolves to a local file: a path, then the folders in `deck: icons:`, then `~/.deckwright/icons/`. If nothing matches, deckwright draws a disc with a letter and records an issue. The repository ships no icons.

### Review settings

| Option or variable | Effect |
|---|---|
| `--bot-name`, `DECKWRIGHT_BOT_NAME` | Name in the reply prefix |
| `--trigger`, `DECKWRIGHT_TRIGGERS` | Mentions without `@`, separated by commas |
| `DECKWRIGHT_STATE_DIR` | Folder for the comment claim file (default `~/.deckwright`) |
| `DECKWRIGHT_ROOT` | Folder that `find` searches (default: the working folder) |

Put `--bot-name` and `--trigger` before the command name.

## Limitations

- `render`, the PowerPoint overflow check and the NUT Buddy add-in need Windows, Microsoft Office and pywin32.
- Without PowerPoint, `verify` cannot measure real text overflow. Open the deck and look at it.
- Fonts that differ from the template font change how text fits.
- This is a public subset of a larger private tool. It includes only the nine components above.
- Charts are limited to what these components draw.
- Review automation changes real documents. Keep version history or a backup.
- think-cell is a trademark of its owner. This project is not affiliated with or endorsed by that owner. It does not include or require think-cell.
- Microsoft, Word, Excel and PowerPoint are trademarks of the Microsoft group of companies. This project is not affiliated with Microsoft.

## Project structure

```text
src/deckwright/          deck engine
  deck.py                command line entry point
  spec.py, schema.py     outline parsing and input checks
  contract.py            what a template allows
  build.py               draws the deck
  verify.py, render.py   checks and PNG export
  components/            one module per component
  review/cli.py          comment review tool
examples/                demo outline and template generator
templates/               blank 16:9 template
tests/                   pytest suite
deck.config.yaml         default frame profile
```

## Development

```bash
pip install -e ".[dev]"
pytest
```

By default, pytest leaves out the tests marked `com`. For all other tests, `tests/conftest.py` blocks the pywin32 imports, so they cannot start Office. The `com` tests start Word, PowerPoint and Excel. Run them only on a Windows test machine with Office, after you close your own documents:

```bash
pip install -e ".[dev,render]"
pytest -m com
```

CI runs the default tests and the demo build on Ubuntu and Windows. See [CONTRIBUTING.md](CONTRIBUTING.md).

## Licence

[MIT](LICENSE)
