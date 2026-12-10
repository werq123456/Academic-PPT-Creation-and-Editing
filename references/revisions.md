# Native revisions and page differences

Run `python scripts/revision.py inspect before.pptx --report objects.json`. Use the actual one-based slide position and native shape ID. The inspection includes existing speaker notes, table cells and native chart series values. Keep the starting deck, a native exported PDF, and its version/hash. Apply a plan to a new output file:

```bash
python scripts/revision.py apply before.pptx revision.json after.pptx --report revision-report.json
```

The optional top-level `source_sha256` locks the starting deck version. The [synthetic plan](../examples/revision.json) uses one `source_updates` entry to update all targets together.

### Read a correction from a source table

An entry supplies `before_table` and `after_table` (UTF-8 CSV or TSV paths relative to the plan), `key_column`, the exact `key`, `value_column`, optional `source_locator` and a `targets` list. Each snapshot needs exactly one matching row. The report records both file hashes, the selector and the source values.

For a chart target supply its slide, shape, series and point. The expected chart category defaults to the table key. Set `category` explicitly when a documented label mapping differs from that key. For a text, table or notes target, supply a `text_template` matching its full editable text segment with exactly one `{value}` marker. Copy the full segment from the actual deck. The marker expands to the exact numeric spelling from the source snapshots. Revise wording or units separately when the scientific interpretation changes.

The revision checks the expected originals before writing a new deck. It adds the reviewed table locator as a labeled source in a revised notes slide, then reopens the chart cache, workbook cell and exact text segments to verify the saved targets. An incompatible target prevents publication of that revision. Confirm that each scientific reference in scope has a binding, including any visible caption that repeats the number.

### Explicit edits

An `operations` entry supplies `op`, `slide`, `before`, `after` and a precise `source_locator`. Use the table below for additional exact changes.

| Operation | Scope |
|---|---|
| `text` | Supply `shape_id`. Replaces one exact substring inside a native paragraph. It can span editable text runs while keeping their paragraph, style and untouched text. Replacement text takes the first affected run's style. Use several explicit edits when distinct styles are required. |
| `table_text` | Supply the native table shape and one-based `cell:[row,column]`. Applies the same text check within that cell only. |
| `notes_text` | Applies the exact substring to an existing native speaker-note body. Use a native editor or the generation helper to create notes when the original slide has none. |
| `chart_value` | Supply native chart `shape_id`, one-based `series` and `point`, exact old/new numeric strings, and the source locator. Updates the PowerPoint cache and matching numeric cell in the embedded XLSX while leaving chart/layout styles alone. |

Chart edits require a private embedded workbook, a simple one-dimensional range, a plain numeric cell and matching cached data. Use a native editor for changed categories, formula-backed or external sheets, shared data or multiple chart axes that require further review. Review the chart and update the title, figure label and notes when they cite the corrected value. The revision report names actual changed parts and checks that other PPTX member bytes are identical. It also records the original and result SHA-256. Keep both versions so the original is available for rollback.

Render with the same native editor and settings. The comparison reports actual changed pages and their raster bounds.

```bash
python scripts/preview.py before.pptx before-preview --report before-render.json
python scripts/preview.py after.pptx after-preview --report after-render.json
python scripts/visual_diff.py before-preview/before.pdf after-preview/after.pdf \
  --allow-page 2 --require-page 2 --report pages.json
```

List `--allow-page` for each page allowed to change; use `--require-page` when there must be a visible change. A notes-only edit can have no visual difference. Align pages by their stable original identity if a work order intentionally reorders or adds slides. Review screenshots and original scientific evidence after the diff. Pixel differences indicate visual changes, while the native member audit covers editable/metadata changes that rendering may not show.
