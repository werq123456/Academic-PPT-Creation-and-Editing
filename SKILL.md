---
name: academic-presentation-creation-and-editing
description: Create native academic PPTX slides from supplied research evidence or revise a real starting deck with scoped object edits, original template layouts, linked chart values, speaker notes, and verifiable page-level differences. Use for academic presentations constrained by audience, timing, slide count and an actual template.
---

# Academic PPT creation and editing

Deliver an editable research deck and a clear record of the evidence and changes in each slide.

## Read the actual work order

- In Harbor read `/input/case.json`, `task.md`, relevant materials and `environment/resources.yaml` when available. Work under `/app/work` and write final outputs under `/app/output`. Resolve bundled scripts relative to the Skill at `/skills/weekly-skill`. Keep the exact `case_id` and original `output_contract` keys and types. Initialize an honest provisional `result.json` once the case is understood.
- Read the actual paper, tables, figure captions, template and starting PPTX where supplied. Use `scripts/paper.py extract` for indexed PDF text and `crop` for traceable source panels. Compare PDF labels, formulas and units with the original rendering. Use real source figures or actual tabular data, and distinguish methods, measured results, hypotheses and limitations. Record exact PDF page and panel/table cells or native object ID plus source version. Do not invent missing values, conditions or interval definitions.
- Establish audience, time and exact pages before drafting. Give each page a contribution to the talk, one supported claim and precise supporting evidence. Plan transition and interpretation notes as well as slide text. Respect the source's uncertainty and use the case's filenames, native template/theme and output formats.

## Choose generation or revision

- **Generate from a template.** Inspect the actual PPTX/POTX using `scripts/deck.py inspect`. Read [the slide plan](references/slide-plan.md) and fill real layout slots with editable text, charts, tables and notes. Preserve canvas, masters, original template styling and recurring elements. Keep time and exact slide count within the case budget. For a supplied image or plotted result preserve the actual crop, visible units and citation or reproduce it from the actual data.
- **Revise supplied slides.** Keep the original deck and preview as the baseline. Locate exact slide and shape identifiers with `scripts/revision.py inspect`. Use [the native revision workflow](references/revisions.md) for source-linked text, table cells, existing notes, or numerical points in native charts. It edits only the named PowerPoint parts and updates a native chart cache together with its editable workbook cell. It rejects ambiguous text matches, stale original values and shared chart targets. For new slots, new slides or complex format changes use `deck.py` on the starting deck or the compatible native editor and audit affected pages. If the template and starter differ, use the actual supplied master in the native tool and validate the resulting layouts.
- **Preserve context.** When adapting length, audience or language, retain original numbers, units, terminology and figure ordering wherever they remain in scope. Check titles, labels, notes and chart data for the same correction. Keep unrelated page geometry, theme/footer and content. Record what changed, why, source/version, and the exact base and output hashes.

## Verify and deliver

1. Use [the source and render checklist](references/source-and-render.md). Export the actual editable PPTX via `scripts/preview.py` (LibreOffice or Windows PowerPoint) or an installed native editor. Produce one real PDF and actual PNG previews. Reopen the native deck and outputs, and check page count, masters/layouts, canvas, fonts, figure crops/content, note coverage, scientific numbers and timing. Review each page at intended size and compare affected pages with the original. For fixed-slide edits use `scripts/visual_diff.py` to record per-page changes from the exported PDFs.
2. Complete `/app/output/result.json` with all original contract fields, actual case ID, evidence, source versions, native deck, true exports, notes if requested, revision records, verified page differences and unresolved issues. Verify paths and actual files. Distinguish unavailable material, scientific uncertainty and tool failure. Preserve useful completed outputs if a required result remains partial.

[Offline example and setup](README.md). Python 3.9+ with python-pptx, lxml, Pillow and PyMuPDF supports authoring, comparison and PDF preparation. Native rendering requires LibreOffice or Windows PowerPoint with pywin32.
