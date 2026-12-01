# Contributing

## Set up

```bash
python -m venv .venv
source .venv/bin/activate          # Windows PowerShell: .venv\Scripts\Activate.ps1
pip install -e ".[dev]"
```

## Before you open a pull request

```bash
pytest
deckwright check examples/demo.md
deckwright build examples/demo.md -o out/demo.pptx
deckwright verify out/demo.pptx --no-com
```

- All four commands must pass.
- If you change drawing code and you have PowerPoint, run `deckwright render out/demo.pptx` and look at every slide.
- Mark a test that starts an Office application with `@pytest.mark.com`. pytest leaves it out by default. Run `pytest -m com` only on a Windows test machine, after you close your own documents.
- A change to the review tool needs a test that uses a closed file where that is possible.

## Content rules

- Use only material that you made, or that you have the right to publish under the MIT licence.
- Do not add third-party slide decks, templates, logos, icons or client data.
- Use invented data in examples and tests.
- The package must work offline. Do not add code that downloads files at run time.

## Add a component

Each module in `src/deckwright/components/` is one component, and the registry finds it by itself. Copy the shape of a small module such as `venn.py`: `SUMMARY`, `NEEDS_SOURCE`, `SCHEMA` and `render(ctx, box, inputs)`. Then add a slide to `examples/demo.md`, and update the component table in the README and the registry test.

## Style

Write documentation in British English with short sentences. Keep code changes small and in the style of the file that you edit.
