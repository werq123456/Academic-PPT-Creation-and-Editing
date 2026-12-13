# Precision OOXML Revision & Pixel Visual-Diff Guide

Use `scripts/revise_deck.py` and `scripts/visual_diff.py` whenever a case supplies an **existing starting PPTX** and asks for targeted content edits, audited data corrections, or multi-round versioned revisions without disturbing untouched slides, masters, layouts, or themes.

> **Decision rule — `revise_deck.py` vs `build_deck.py` (`mode: "edit"`):**
> - Use **`revise_deck.py`** for surgical edits on existing slides (updating numbers across chart cache + embedded `.xlsx` + titles + table cells + speaker notes while keeping every untouched OOXML part **byte-identical**).
> - Use **`build_deck.py build`** with `"mode": "edit"` and `"starting_deck": "/input/baseline.pptx"` when adding new slides, reordering/dropping slides (`keep_slides`), inserting new cropped figures/charts/tables, or adding speaker notes to slides that previously had no `notesSlide`.
> - Both tools compose cleanly: run `build_deck.py` for structural edits, then `revise_deck.py` for surgical value syncing, or vice versa.

---

## 1. Inspect the Starting Deck First

```bash
python3 "$SKILL_DIR/scripts/revise_deck.py" inspect /input/baseline.pptx \
  --report /app/work/baseline_objects.json
```

This records:
- `sha256` of the baseline deck (lock it in your plan via `"source_sha256"` to guarantee version integrity),
- exact 1-based `slide` numbers,
- exact `shape_id` for every text box, title, table, picture, and native chart,
- 1-based `series` and `point` indices, category labels, and current cached values for every chart,
- exact `table_cells` text (addressed 1-based as `"cell": [row, col]`),
- exact speaker `notes` text.

Keep the baseline `.pptx` untouched and render a baseline PDF immediately so you have a verifiable rollback point and visual diff baseline:

```bash
python3 "$SKILL_DIR/scripts/render_and_audit.py" \
  /input/baseline.pptx /app/work/before_preview \
  --out-report /app/work/before_audit.json
```

---

## 2. Atomic Source-Linked Updates (`source_updates`)

When a revised CSV/TSV table or erratum changes a measured number that appears in **multiple places** (e.g., native chart bar + embedded Excel cell + slide headline + table cell + speaker notes), bind ALL targets to ONE `source_updates` entry so drift is impossible:

```json
{
  "source_sha256": "<optional baseline sha256>",
  "source_updates": [
    {
      "before_table": "evaporation_before.csv",
      "after_table": "evaporation_reviewed.csv",
      "key_column": "system",
      "key": "Bi-Layer",
      "value_column": "flux_kg_m2_h",
      "source_locator": "evaporation_reviewed.csv (system=Bi-Layer, flux_kg_m2_h)",
      "targets": [
        { "op": "chart_value", "slide": 3, "shape_id": 3, "series": 1, "point": 3, "category": "Bi-Layer (Ours)" },
        { "op": "text", "slide": 3, "shape_id": 2, "text_template": "Achieves {value} kg m^-2 h^-1" },
        { "op": "table_text", "slide": 3, "shape_id": 4, "cell": [4, 2], "text_template": "{value} +/- 0.11" },
        { "op": "notes_text", "slide": 3, "text_template": "to {value} kg per square meter" }
      ]
    }
  ]
}
```

You can also use `"before_value"` + `"after_value"` + `"source_locator"` when a correction comes directly from a PDF paper/erratum without a standalone CSV/TSV file.

What `revise_deck.py apply` guarantees automatically:
1. Verifies the old value in every chart cache, embedded `.xlsx` worksheet cell, text run, table cell, and notes paragraph **before** modifying anything.
2. Checks that the new chart value lies inside any fixed `<c:valAx>` min/max axis bounds (refusing silent clipping).
3. Updates `<c:numCache>` AND the embedded `.xlsx` worksheet cell atomically.
4. Replaces text across split XML `<a:r>` runs without clobbering original fonts, colors, or paragraph styles.
5. Appends `"Revised value source: <source_locator>"` to modified speaker notes.
6. Verifies that **every single PPTX ZIP member outside the scoped edit set is byte-identical**.
7. Reopens the saved `.pptx` and re-verifies every bound chart cache, embedded `.xlsx` cell, text target, and note citation (`verified_after_reopen: true`).

---

## 3. Standalone Explicit Edits (`operations`)

For targeted non-numeric edits (audience tone rewrites, unit fixes, terminology alignment, legend/table text updates), add entries under `"operations"`:

| `op` | Required fields | Notes |
|---|---|---|
| `text` | `slide`, `shape_id`, `before`, `after`, `source_locator` | Replaces 1 unambiguous match across runs; preserves formatting. |
| `table_text` | `slide`, `shape_id`, `cell: [row, col]`, `before`, `after`, `source_locator` | 1-based row/column cell edit. |
| `notes_text` | `slide`, `before`, `after`, `source_locator` | Edits existing `notesSlide` body. |
| `chart_value` | `slide`, `shape_id`, `series`, `point`, `before`, `after`, `source_locator` (+ optional `category`) | Updates chart cache + embedded `.xlsx` cell together. |

Apply the plan:

```bash
python3 "$SKILL_DIR/scripts/revise_deck.py" apply \
  /input/baseline.pptx /app/work/revision_plan.json /app/output/revised_deck.pptx \
  --report /app/output/revision_report.json
```

---

## 4. Pixel-Level Visual Diff Verification (`visual_diff.py`)

Render the revised deck with the **same renderer and DPI**, then verify that ONLY intended slides changed pixels:

```bash
python3 "$SKILL_DIR/scripts/render_and_audit.py" \
  /app/output/revised_deck.pptx /app/output/previews \
  --out-report /app/output/render_audit.json

python3 "$SKILL_DIR/scripts/visual_diff.py" \
  /app/work/before_preview/baseline.pdf /app/output/previews/revised_deck.pdf \
  --allow-page 3 --require-page 3 \
  --diff-dir /app/output/visual_diffs \
  --report /app/output/visual_diff.json
```

- `--allow-page N` (repeatable): fails with exit code 1 if any slide outside the allowed set shows pixel drift.
- `--require-page N` (repeatable): fails if an expected visual edit produced zero visible change (notes-only edits should omit `--require-page`).
- `--page-map 1:1,2:3,...`: aligns surviving slides when slides were added, deleted, or reordered.
- `--diff-dir`: outputs crisp 3-panel `diff-slide-NN.png` images (`Before | After (red box) | Amplified Pixel Delta`) for immediate visual audit.
