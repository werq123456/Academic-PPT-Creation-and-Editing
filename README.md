# Academic PPT Creation and Editing

Build a research presentation from a real PowerPoint template and source evidence. Revise a native starting deck with a precise change plan, preserve unrelated parts, then compare the actual rendered pages.

## Run locally

Use [SKILL.md](SKILL.md), the case work order and original materials. Python 3.9+ with `python -m pip install -r requirements.txt` supports the included commands. LibreOffice or Microsoft PowerPoint is used for the actual rendering. In Harbor, read input under `/input` and save final files under `/app/output`.

### Fictional demonstration

[Brief](examples/brief.md) · [Two-slide generation plan](examples/build.json) · [Revision plan](examples/revision.json) · [Expected output](examples/example-output.md)

```bash
python examples/make_template.py out/template.pptx
python -c "from shutil import copyfile; copyfile('examples/build.json', 'out/build.json')"
python scripts/deck.py build out/build.json out/before.pptx --report out/build-map.json
python scripts/revision.py inspect out/before.pptx --report out/objects.json
python scripts/revision.py apply out/before.pptx examples/revision.json out/after.pptx --report out/revision-report.json
python scripts/preview.py out/before.pptx out/before-preview --report out/before-render.json
python scripts/preview.py out/after.pptx out/after-preview --expect "2=Setting B scored 0.47" --report out/after-render.json
python scripts/visual_diff.py out/before-preview/before.pdf out/after-preview/after.pdf --allow-page 2 --require-page 2 --report out/pages.json
```

The example is fictional and all native decks and previews are generated at runtime. See [the slide plan](references/slide-plan.md), [revision operations](references/revisions.md), and [source and render guide](references/source-and-render.md). Version 1.0.0. The offline generation, PDF and preview helpers build on the companion Paper to Academic Presentation Skill. The native change and page diff helpers are specific to revision and version checking.
