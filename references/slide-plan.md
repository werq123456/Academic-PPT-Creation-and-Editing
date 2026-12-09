# Slide plan and template workflow

Inspect the actual source first:

```bash
python scripts/deck.py inspect template.pptx --report template-map.json
python scripts/deck.py inspect starting-deck.pptx --report existing-slides.json
```

The inventory contains dimensions, each master/layout and its package identity, placeholder indices and geometry, and existing native slide and shape IDs. Use the actual slide's title, body and image placeholders. Where permitted, use an explicit box for a new editable object within a legitimate layout slot. Preserve template footers or logos through the supplied master.

| Key | Use |
|---|---|
| `mode` | `new` creates slides from the supplied master/layout template. Template example slides are removed while masters and layouts are retained. `edit` starts with the original `starting_deck` and keeps its slides. |
| `template` | Original PPTX/POTX path. When both template and starting deck are specified in edit mode, the helper checks that the starting deck already includes the supplied master/layout/theme. |
| `input_id`, `audience` | Input/work-order identity and audience. |
| `slide_count`, `max_slides`, `max_seconds` | Optional exact page count and budgets from the work order. `seconds` on each planned slide supports the duration check. Record timing for preserved slides too; when any page is untimed, the total is partial and the report flags it. |
| `sources` | A list of `{id,file,locator,version?}`. Prefer disambiguated locators such as PDF page + figure panel, results subsection, original data sheet and row/column. Use hashes and figure-crop receipts where helpful. |
| `slides` | Each entry has stable `id`, `role`, `evidence` and optional claim/uncertainty. For a new slide set `title` and a layout index, name, or `{master,index/name}` from the inspection report. For an existing slide set one-based `slide` and target its actual objects. |
| `placeholders` | `[{idx,paragraphs:[{text,evidence,level?,font_pt?}]}]`. Use inherited fonts by default. `replace_existing:true` permits rewriting just that placeholder in edit mode. |
| `elements` | New native `chart`, `table` or `text` shapes, or a source `image`. Use one of `placeholder` (idx) and `box_inches:[left,top,width,height]`. Each needs `id` and `evidence`. |
| `notes` | A string or `{guide,transition?,questions?}`. The script writes native notes and actual source locators. Include interpretation or an intended transition. |
| `edits` | `[{shape_id,before,after,evidence}]`. Each edit must match a unique string within one native text run under the given shape. Other objects are kept. |

### New elements

- `chart` needs `chart_type` (`column`, `bar`, `line`), `categories`, `units` and `series:[{label,values,evidence}]`. Use the actual source values in the same order as categories. The optional axis object accepts minimum, maximum and major_unit when the case requires a stable scale. Set `data_labels:true` for direct labels and `number_format` (such as `0.00`) to retain source decimal precision. For bars use label_position and label_color to place readable values inside or outside the mark. Complex axes, interval encodings or figure annotations may require the original figure or a native chart-specific authoring step.
- `table` needs a rectangular `rows` matrix. Record the exact source rows and columns. Preserve original units and footnotes nearby.
- `image` needs the actual `file` and evidence ID. `figure` and `caption` can record the source identity in the report. Images fit without cropping or stretching. Add required visible caption text to a native placeholder or text element. Use an exact PDF crop for a published figure where authorized and keep its crop record.
- `text` needs `text` and optionally `font_pt`. Prefer matching the template's inherited styles. Use native placement for an addendum where the template lacks a suitable placeholder.

Build with `python scripts/deck.py build plan.json talk.pptx --report slide-map.json`. Pass paths relative to the plan's directory or local absolute paths. After saving, the helper reopens the native PPTX and compares supplied master/layout/theme XML. In edit mode the report names untouched slide parts that were checked. For a multi-run rewrite apply the targeted change in a native editor and review the surrounding formatting.
