---
name: academic-presentation-creation-and-editing
description: Create natively editable academic PPTX presentations from actual research papers, datasets, and real PPTX/POTX templates, OR perform precision scoped OOXML revisions on existing decks (atomically syncing CSV/TSV or verified numerical corrections across native chart caches, embedded XLSX workbooks, titles, tables, and speaker notes with byte-identical untouched parts and pixel-level before/after PDF diffing). Use for academic talks, group meetings, defenses, reviews, and iterative slide revisions.
---

# Academic PPT Creation & Precision Editing (`academic-presentation-creation-and-editing`)

Use this skill to transform a research paper (PDF/text/data tables) into an audience- and time-budgeted, source-traceable, natively editable academic PPTX presentation, OR to perform scoped, auditable revisions on an existing starting `.pptx` with real rendered PDF/PNG previews and page-level visual diffs.

## 0. Setup & Core Ground-Truth Rules

```bash
export SKILL_DIR="${SKILL_DIR:-/skills/weekly-skill}"
[ -d "$SKILL_DIR/scripts" ] || export SKILL_DIR="$(cd "$(dirname "${BASH_SOURCE[0]:-$0}")" && pwd)"
mkdir -p /app/work /app/output
```

### Non-Negotiable Rules
1. **Primary Files Are Ground Truth**: Read `/input/case.json`, `task.md`, full extracted PDF pages, actual CSV/XLSX tables, and the real `.pptx`/`.potx` template or starting deck. Never fabricate metrics, sample sizes, units, figure numbers, or override actual paper content with noisy domain labels.
2. **Restructure for Audience & Duration (Never Copy-Paste Sections)**: Select the appropriate arc and bullet density from `$SKILL_DIR/references/audience_profiles.json` for the work order's exact audience, duration (`max_seconds`), and slide limit (`slide_count` / `max_slides`). Give every slide **one clear assertion claim** backed by exact paper evidence.
3. **Strict Evidence Traceability & Figure Honesty**: Map every slide claim, number, table, chart, and cropped figure back to exact PDF page + figure/table/section locators. Explicitly distinguish `experimental_data` vs `schematic_diagram` vs `prior_work` (never present a schematic or prior baseline as new experimental data).
4. **Preserve Real Masters, Layouts & Untouched Slides**: Always inspect the actual `.pptx`/`.potx` first and build inside its real placeholders/layouts so masters, themes, fonts, logos, and footers stay intact. When editing an existing deck, leave unrelated slides, masters, and footers untouched.
5. **Complementary Speaker Notes (No Verbatim Parroting)**: Write native speaker notes covering delivery guidance, how to walk the audience through the figure, transitions, experimental conditions/caveats, and anticipated Q&A — never copy-paste slide bullets verbatim.
6. **Early-Save & Visual Verification**: Save a complete editable `.pptx`, rendered `.pdf`, per-slide `.png` + `contact_sheet.png`, evidence/revision records, and `/app/output/result.json` within your first ~15 turns, then visually inspect the rendered PNGs and refine any crowded or overlapping slides.

---

## 1. Execution Workflow

### Step 1 — Evidence-First Intake (Papers, Figures, Tables & Template/Deck Inventory)

```bash
python3 "$SKILL_DIR/scripts/paper_intake.py" inspect \
  --input-dir /input \
  --work-dir /app/work
```

Immediately read `/app/work/intake_summary.md`, `/app/work/template_inventory.json`, and the full extracted text `/app/work/pdf_text_*.json`:
- Record exact `case_id`, required `output_contract` fields, audience, duration (`max_seconds`), slide count/limit, and whether the task requires creating a new deck or revising an existing starting deck.
- Check `extracted_figures/` (embedded raster figures auto-extracted with nearest captions) and `figure_anchors` (exact PDF page + point coordinates of `Figure`/`Table` captions).
- Check `template_inventory.json` for exact slide dimensions, layout indices/names, placeholder `idx` numbers, theme fonts, and existing `slide_number` / `shape_id` values.

When a paper figure is vector-drawn or multi-panel and needs a clean high-DPI crop, inspect the reference page PNG in `/app/work/pdf_pages/` and crop with exact coordinates:

```bash
python3 "$SKILL_DIR/scripts/paper_intake.py" crop \
  /input/paper.pdf /app/work/crops/fig2.png \
  --page 4 --rect 50 90 545 360 --dpi 240 \
  --report /app/work/crops/fig2.json
```

Use native editable `chart` / `table` objects when clean tabular numbers are supplied; retain a high-DPI crop when the original visual encoding, microscopy, or complex annotations would lose fidelity if redrawn.

---

### Step 2 — Choose Mode A (Create or Structural Edit) OR Mode B (Surgical Source-Linked Revision)

#### Mode A — Create New Deck on Template OR Structural Slide Edit (`build_deck.py`)
Consult `$SKILL_DIR/references/slide_plan_guide.md` and `$SKILL_DIR/references/audience_profiles.json`, then write `/app/work/slide_plan.json`:
- For **new deck creation**: set `"mode": "new"` with `"template": "/input/template.potx"` (or `.pptx`, or omit `"template"` for clean 16:9 fallback).
- For **structural edits** on an existing deck (adding/reordering/dropping slides via `"keep_slides"`, inserting figures/charts/tables, or adding notes to slides without a `notesSlide`): set `"mode": "edit"` with **`"starting_deck": "/input/baseline.pptx"`** and optional `"keep_slides"` / `"edits"`.
- Register every paper/table/figure source under `sources[]` with `id`, `file`, `locator`, and `evidence_kind`. Use `**Lead-in phrase:** concise point` for crisp bullets (<=4–5 per slide), real placeholder `idx` values from `template_inventory.json`, and structured `notes` (`guide`, `figure_reading`, `transition`, `caveats`, `questions`).

```bash
python3 "$SKILL_DIR/scripts/build_deck.py" build \
  /app/work/slide_plan.json /app/output/presentation.pptx \
  --out-map /app/output/slide_evidence_map.json \
  --out-notes /app/output/speaker_notes.md
cp /app/work/slide_plan.json /app/output/slide_plan.json
```

#### Mode B — Surgical OOXML Revision & Atomic Source-Table Sync (`revise_deck.py`)
Use Mode B whenever revising an existing starting `.pptx` **in place at object scope**—especially when an audited value correction in a CSV/TSV table or erratum must stay consistent across native PowerPoint chart bars, embedded `.xlsx` workbook, headlines, table cells, and speaker notes while proving **every untouched PPTX part is byte-identical**. See `$SKILL_DIR/references/revision_and_diff_guide.md`.

```bash
# 1. Inspect exact slide numbers, shape_ids, chart series/points, tables, notes & baseline SHA-256
python3 "$SKILL_DIR/scripts/revise_deck.py" inspect /input/baseline.pptx \
  --report /app/work/baseline_objects.json

# 2. Render baseline PDF before editing (for rollback & pixel visual diff)
python3 "$SKILL_DIR/scripts/render_and_audit.py" \
  /input/baseline.pptx /app/work/before_preview \
  --dpi 150 --out-report /app/work/before_audit.json

# 3. Apply atomic source_updates and/or explicit text/table_text/notes_text/chart_value operations
python3 "$SKILL_DIR/scripts/revise_deck.py" apply \
  /input/baseline.pptx /app/work/revision_plan.json /app/output/presentation.pptx \
  --report /app/output/revision_report.json
```

*(Modes A and B compose cleanly when a task needs both structural slide changes and atomic chart-workbook syncing.)*

---

### Step 3 — Native Office Render, Contact Sheet, Geometric Audit & Optional Visual Diff

```bash
python3 "$SKILL_DIR/scripts/render_and_audit.py" \
  /app/output/presentation.pptx /app/output/preview \
  --dpi 150 \
  --map /app/output/slide_evidence_map.json \
  --out-report /app/output/render_audit.json
```

Inspect `/app/output/render_audit.json` and visually inspect `/app/output/preview/contact_sheet.png` (and individual `slide-*.png` files):
- Confirm `verdict != "FAIL"`, exact slide count, zero blank slides, readable fonts, zero severe `shape_overlaps`, and zero `clipped_shapes`. Fix crowding or overlaps and re-render (1–2 quick passes).
- **For revisions on a starting deck**, run pixel-level visual diff between before/after PDFs to verify strict edit locality (pass `--page-map 1:1,2:3` if slides were added/removed):

```bash
python3 "$SKILL_DIR/scripts/visual_diff.py" \
  /app/work/before_preview/baseline.pdf /app/output/preview/presentation.pdf \
  --allow-page 3 --require-page 3 \
  --diff-dir /app/output/visual_diffs \
  --report /app/output/visual_diff.json
```

---

### Step 4 — Assemble & Verify `/app/output/result.json`

```bash
python3 "$SKILL_DIR/scripts/build_result.py" \
  --case-json /input/case.json \
  --status completed \
  --summary "Concise factual summary of academic deck creation/revision, template preservation, evidence mapping, and verified PDF/PNG previews." \
  --pptx /app/output/presentation.pptx \
  --pdf /app/output/preview/presentation.pdf \
  --preview-dir /app/output/preview \
  --evidence-map /app/output/slide_evidence_map.json \
  --notes-md /app/output/speaker_notes.md \
  --render-audit /app/output/render_audit.json \
  --revision-report /app/output/revision_report.json \
  --visual-diff-report /app/output/visual_diff.json \
  --intake-json /app/work/intake_report.json \
  --plan-json /app/output/slide_plan.json \
  --out /app/output/result.json
```

*(Omit `--evidence-map`, `--notes-md`, `--revision-report`, or `--visual-diff-report` if not produced in this mode.)* If `/input/case.json` defines custom `output_contract` fields, write them to `/app/work/extra_fields.json` and pass `--extra-fields /app/work/extra_fields.json`. Verify `contract_check.all_verified == true`.

## 2. Exception Handling

Consult `$SKILL_DIR/references/troubleshooting.md` for recovery commands:
- **Scanned/image-only PDF**: Run `tesseract` on rendered page PNGs in `/app/work/pdf_pages/` and log OCR in `uncertainties`.
- **Missing figure, bitmap-only table, or encrypted PDF**: Never fabricate values; deliver verified partial outputs with `--status partial` and log exact gaps via `--uncertainty`.
- **Font substitution or renderer limits**: Log exact PDF fonts from `render_audit.json` transparently in `uncertainties`; never fabricate mock PDFs or screenshots.
