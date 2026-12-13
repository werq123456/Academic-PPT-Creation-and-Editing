# Synthetic Example Output Summary (Illustrative Offline Fixture Only)

> **Notice:** This summary illustrates the expected output structure produced by running `python scripts/self_test.py` on the synthetic offline desalination example (`examples/paper_excerpt.md` + `examples/evaporation_before.csv` -> `examples/evaporation_reviewed.csv`). It is NOT a formal competition case output.

1. **Creation (`build_deck.py --mode new` + `render_and_audit.py`)**:
   - Generates a 4-slide 16:9 editable PPTX on a real `.potx` template (`290 s / 300 s` pacing budget), with native PowerPoint column chart, styled table, bold-lead-in bullets, source footers, speaker notes, rendered PDF, PNG previews, and `contact_sheet.png`.
   - `template_preserved_intact: true`, `batch_consistency.single_master_coverage_pct: 100.0`, `verdict: PASS`.
2. **Atomic Source-Linked Precision Revision (`revise_deck.py apply`)**:
   - Reads the reviewed Bi-Layer flux (`2.48` -> `2.61 kg m^-2 h^-1`) directly from `evaporation_before.csv` and `evaporation_reviewed.csv`.
   - Atomically updates Slide 3's native chart XML `<c:numCache>`, embedded `.xlsx` worksheet cell, Slide 3 title, Slide 3 table cell `[4, 2]`, and Slide 3 speaker notes (appending `Revised value source: ...`), then reopens the `.pptx` to verify all 4 targets (`verified_after_reopen: true`).
   - Leaves Slides 1, 2, 4, masters, layouts, and theme **byte-identical** inside the PPTX ZIP archive.
3. **Pixel-Level Visual Diff (`visual_diff.py`)**:
   - Compares native-exported `before.pdf` vs `after.pdf` at 120 DPI.
   - Confirms `changed_pages: [3]`, `unchanged_pages: [1, 2, 4]`, `outside_requested_scope: []`, `verdict: PASS`, and saves a 3-panel visual diff (`diff-slide-03.png`).
