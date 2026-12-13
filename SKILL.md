---
name: academic-presentation-creation-and-editing
description: Create native academic PPTX presentations from actual research papers, datasets, and real PPTX/POTX templates, OR perform precision scoped OOXML revisions on existing decks (atomically syncing CSV/TSV or verified numerical corrections across native PowerPoint chart caches, embedded XLSX workbooks, titles, tables, and speaker notes with byte-identical untouched parts and pixel-level before/after PDF diffing). Use for academic talks, group meetings, defenses, grant/committee reviews, and multi-round slide revisions.
---

# Academic PPT Creation & Precision Editing Skill

Produce publication-grade, **100% natively editable** academic PPTX decks with slide-level source provenance, speaker notes, real PDF/PNG rendered previews, and **byte-identical / pixel-diff verified revisions**.

> **Paths in Harbor:** Read `/input/case.json`, `task.md`, and real input files under `/input`. Write scratch work under `/app/work` and final deliverables under `/app/output` (including `/app/output/result.json`). Resolve bundled scripts relative to `/skills/weekly-skill/scripts/`.

---

## Mandatory First Steps (Every Case)

1. **Read the work order and ingest all real materials in ONE command:**
   ```bash
   python /skills/weekly-skill/scripts/paper_intake.py inspect \
     --input-dir /input --work-dir /app/work/intake
   ```
   Read `/app/work/intake/intake_report.json` and the extracted paper/table text. Never assume numbers, units, figure labels, or domain content from filenames or prompt summaries.
2. **Choose the right workflow** based on `/input/case.json` and `task.md`:
   - **Path A — Create a new deck** from research materials + a supplied `.pptx`/`.potx` template (`build_deck.py build` with `"mode": "new"` and `"template": "/input/template.potx"`).
   - **Path B — Precision edit an existing `.pptx`** (scoped text/table/notes/chart-value corrections, CSV/TSV-linked updates, or audience/language rewrites while preserving untouched slides byte-identically: `revise_deck.py` + `visual_diff.py`).
   - **Path C — Structural edit** on an existing `.pptx` (add/reorder/drop slides via `keep_slides`, insert cropped figures or new native charts/tables, or add notes to slides without a `notesSlide`: `build_deck.py build` with `"mode": "edit"` and `"template": "/input/baseline.pptx"`, optionally followed by `revise_deck.py` + `visual_diff.py`).
3. **Save early, verify, then refine:** Produce and render a clean end-to-end deliverable + provisional `/app/output/result.json` early, then iterate on visual polish and notes quality.

---

## Path A — Create an Evidence-Backed Academic Deck (`build_deck.py`)

### Step A1: Crop Original Paper Figures (When Needed)
- **Crop the actual PDF figure** (`paper_intake.py crop`) for microscopy, gel/blot, spectra, architecture schematics, or plots whose raw data is absent. Never fabricate curves or insert placeholder boxes.
- **Build native editable PPTX charts/tables** ONLY from exact numerical tables/CSV/TSV/XLSX in the paper or dataset.
```bash
python /skills/weekly-skill/scripts/paper_intake.py crop \
  /input/paper.pdf /app/work/crops/fig2.png \
  --page 4 --rect 72 110 520 430 --dpi 260 \
  --report /app/work/crops/fig2_receipt.json
```

### Step A2: Plan Narrative, Audience, and Time Budget
Check [references/audience_profiles.json](references/audience_profiles.json) and [references/slide_plan_guide.md](references/slide_plan_guide.md):
- **Quick pacing heuristic:** ~1–1.3 slides/min (`<= 5 min` -> 4–6 slides; `10 min` -> 8–11 slides; `15–20 min` -> 12–16 slides), strictly respecting any explicit `slide_count` / `max_slides` / `duration` constraint in `task.md`.
- **One claim per slide:** Assertion headline (1–2 lines, `<= 14` words) + `<= 4–5` scannable bullets with `**Bold Lead-in:**` (no copied paper paragraphs!) + paired figure/chart/table + concise citation footer + structured `notes` (`guide`, `figure_reading`, `caveats`, `transition`, `questions`).
- **Evidence discipline:** Every slide/element cites exact `sources` IDs (`file`, `locator`, `evidence_kind`: `experimental_data` | `theoretical_model` | `prior_work` | `schematic_diagram` | `method_spec` | `uncertainty_note`). Never alter significant figures, units, or sample sizes (`n`, SD vs SEM vs 95% CI).

### Step A3: Build Native PPTX + Evidence Map + Speaker Notes
Include `"template": "/input/template.potx"` (or omit `"template"` for clean 16:9 fallback) inside `/app/work/slide_plan.json`, then run:
```bash
python /skills/weekly-skill/scripts/build_deck.py build \
  /app/work/slide_plan.json /app/output/presentation.pptx \
  --out-map /app/output/slide_evidence_map.json \
  --out-notes /app/output/speaker_notes.md
```

---

## Path B — Precision Scoped OOXML Revision & Visual Diff (`revise_deck.py`)

Use Path B whenever revising an existing starting `.pptx` (especially when an audited numerical update in a CSV/TSV table or paper must stay consistent across chart bars, embedded Excel workbook, headlines, table cells, and speaker notes). See [references/revision_and_diff_guide.md](references/revision_and_diff_guide.md) for the complete JSON schema.

### Step B1: Inspect Starting Deck & Render Baseline PDF
```bash
python /skills/weekly-skill/scripts/revise_deck.py inspect /input/baseline.pptx \
  --report /app/work/baseline_objects.json

python /skills/weekly-skill/scripts/render_and_audit.py \
  /input/baseline.pptx /app/work/before_preview \
  --out-report /app/work/before_audit.json
```
Always keep `/input/baseline.pptx` untouched and lock its SHA-256 via `"source_sha256"` in `/app/work/revision_plan.json`.

### Step B2: Apply Atomic `source_updates` and/or Explicit `operations`
- Use **`source_updates`** when a corrected number in `before_table` -> `after_table` (CSV/TSV) or verified erratum (`before_value` -> `after_value`) drives multiple targets (`chart_value`, `text`, `table_text`, `notes_text`). `revise_deck.py` updates the chart `<c:numCache>` and embedded `.xlsx` cell together, checks fixed axis limits, appends `"Revised value source: <locator>"` to notes, proves every untouched ZIP part is byte-identical, and reopens the saved PPTX to verify every bound edit.
- Use **`operations`** for explicit `text`, `table_text`, `notes_text`, or `chart_value` edits (audience/language/terminology updates).
```bash
python /skills/weekly-skill/scripts/revise_deck.py apply \
  /input/baseline.pptx /app/work/revision_plan.json /app/output/revised_deck.pptx \
  --report /app/output/revision_report.json
```

---

## Render, Visually Audit, Diff, and Package `/app/output/result.json`

1. **Render to real PDF + PNG previews + contact sheet + geometric/consistency audit:**
   ```bash
   python /skills/weekly-skill/scripts/render_and_audit.py \
     /app/output/presentation.pptx /app/output/previews \
     --map /app/output/slide_evidence_map.json \
     --out-report /app/output/render_audit.json
   ```
   Visually inspect `/app/output/previews/contact_sheet.png` (and any flagged slide PNGs). Fix any text overflow, overlap, clipped image, or wrong chart label before delivering.
2. **For revision tasks, prove page-level edit locality via pixel diff:**
   ```bash
   python /skills/weekly-skill/scripts/visual_diff.py \
     /app/work/before_preview/baseline.pdf /app/output/previews/revised_deck.pdf \
     --allow-page 3 --require-page 3 \
     --diff-dir /app/output/visual_diffs \
     --report /app/output/visual_diff.json
   ```
   *(Pass `--page-map 1:1,2:3` if slides were inserted/removed. Inspect `diff-slide-NN.png` to confirm zero unintended layout ripple.)*
3. **Assemble `/app/output/result.json` matching every `/input/case.json` `output_contract` key:**
   ```bash
   python /skills/weekly-skill/scripts/build_result.py \
     --case-json /input/case.json \
     --pptx /app/output/presentation.pptx \
     --preview-dir /app/output/previews \
     --evidence-map /app/output/slide_evidence_map.json \
     --notes-md /app/output/speaker_notes.md \
     --render-audit /app/output/render_audit.json \
     --revision-report /app/output/revision_report.json \
     --visual-diff-report /app/output/visual_diff.json \
     --intake-json /app/work/intake/intake_report.json \
     --out /app/output/result.json
   ```

---

## Hard Quality & Honesty Guardrails
- **Never fabricate data, citations, or software state:** Missing figures, bitmap-only tables without raw CSV, missing fonts, or unavailable LibreOffice/PowerPoint must be logged honestly in `uncertainties` and `status: "partial"` when applicable.
- **Strict evidence fidelity:** Distinguish measured empirical results from prior work, schematics, and unverified hypotheses; preserve exact decimals, units, and error-bar definitions.
- **Troubleshooting:** Consult [references/troubleshooting.md](references/troubleshooting.md) if LibreOffice/PowerPoint export, chart editing, or font substitution issues arise.
