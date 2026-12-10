# Academic PPT Creation and Editing

Build a research presentation from a real PowerPoint template and source evidence. Bind a corrected source value to its native chart, conclusion and speaker notes, then compare the actual rendered pages.

## Run locally

Use [SKILL.md](SKILL.md), the case work order and original materials. Python 3.9+ with `python -m pip install -r requirements.txt` supports the included commands. LibreOffice or Microsoft PowerPoint is used for the actual rendering. In Harbor, read input under `/input` and save final files under `/app/output`.

### Fictional demonstration

[Brief](examples/brief.md) · [Generation plan](examples/build.json) · [Source-linked revision](examples/revision.json) · [Observed output](examples/example-output.md)

```bash
python examples/make_template.py out/template.pptx
mkdir -p out/examples
cp examples/build.json out/build.json
cp examples/brief.md out/examples/brief.md
python scripts/deck.py build out/build.json out/before.pptx --report out/build-map.json
python scripts/revision.py inspect out/before.pptx --report out/objects.json
python scripts/revision.py apply out/before.pptx examples/revision.json out/after.pptx --report out/revision-report.json
python scripts/preview.py out/before.pptx out/before-preview --report out/before-render.json
python scripts/preview.py out/after.pptx out/after-preview --expect "2=Setting B scored 0.47" --report out/after-render.json
python scripts/visual_diff.py out/before-preview/before.pdf out/after-preview/after.pdf --allow-page 2 --require-page 2 --report out/pages.json
```

The fictional correction comes from [the initial table](examples/contrast-before.csv) and [the reviewed table](examples/contrast-reviewed.csv). The same bindings synchronized the result with both 0.47 and an independently tested 0.44 version of the reviewed table. The chart stayed editable, and the first page had zero raster differences in both PowerPoint PDF comparisons.

See [the slide plan](references/slide-plan.md), [revision operations](references/revisions.md), and [the source and render guide](references/source-and-render.md). Version 1.1.0. The offline generation, PDF and preview helpers build on the companion Paper to Academic Presentation Skill.
