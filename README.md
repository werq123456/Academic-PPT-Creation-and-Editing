# Academic PPT Creation & Precision Editing (`academic-presentation-creation-and-editing`)

An end-to-end, natively editable academic presentation authoring, precision OOXML revision, and pixel-level visual verification Skill designed for scientific talks, group meetings, defenses, project reviews, and iterative revisions.

## Key Capabilities

1. **Universal Evidence Intake (`scripts/paper_intake.py`)**: Extracts full page-indexed text, figure/table captions, tabular data (CSV/TSV/XLSX), and SHA-256 source hashes from PDFs and data files; inspects real `.pptx`/`.potx` masters, layouts, theme fonts, and installed system fonts; crops high-DPI figures directly from PDF pages.
2. **Evidence-Led Native Deck Authoring (`scripts/build_deck.py`)**: Builds natively editable `.pptx` slides directly on supplied `.pptx`/`.potx` templates (`--mode new` or `--mode edit` with `keep_slides`), supporting bold-lead-in bullets, native editable charts and tables, aspect-ratio-safe PDF crops, KPIs, callout cards, equations, source provenance footers, and structured speaker notes (`slide_evidence_map.json` + `speaker_notes.md`). Verifies template XML preservation via canonical XML SHA-256 checks.
3. **Atomic Source-Linked OOXML Precision Revision (`scripts/revise_deck.py`)**: Inspects native slide object IDs, chart series/points, table cells, and notes; applies scoped edits at the ZIP/OOXML level so **every untouched PPTX part remains byte-identical**. Supports `source_updates` linking a `before_table` -> `after_table` CSV/TSV cell (or verified erratum) atomically across native chart `<c:numCache>`, embedded `.xlsx` worksheet cell, headlines, table cells, and speaker notes—with fixed-axis bounds checks, automatic note source citations, and post-save reopen verification.
4. **Native Render, Geometric Audit & Pixel-Level Visual Diff (`scripts/render_and_audit.py`, `scripts/visual_diff.py`)**: Renders real PDFs and PNG previews via LibreOffice Impress or Windows PowerPoint, runs text-overlap/clipping/font/batch-consistency checks, generates contact sheets, and compares before/after PDFs pixel-by-pixel with `--allow-page`, `--require-page`, `--page-map`, and 3-panel red-highlighted diff PNGs.
5. **Dynamic Contract Packaging (`scripts/build_result.py`)**: Assembles `/app/output/result.json` covering every `/input/case.json` `output_contract` key, verified file inventory, revision logs, visual diff verdicts, and honest uncertainties.

## Dependencies

Python 3.9+ with packages listed in `requirements.txt`:

```bash
pip install -r requirements.txt
```

Native PPTX-to-PDF rendering requires LibreOffice (`soffice`) on Linux/macOS/Windows or Microsoft PowerPoint (`pywin32`) on Windows.

## Offline Verification (`scripts/self_test.py`)

Run the self-contained offline test suite (uses synthetic desalination data in `examples/`):

```bash
python scripts/self_test.py
```

Pass `--save-preview-dir /tmp/ppt_preview` to export rendered contact sheets and the 3-panel visual diff PNG for human inspection.
